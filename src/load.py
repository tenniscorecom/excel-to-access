"""src/load.py — Excel を SQLite の表「明細」に入れる。

明細は「行の有効期間」で持つ。1 行 = 「全く同じ中身の行が、初日から、終了日の前日まで毎日あった」。
初日はその行が最初に出た日、終了日はその行が初めて無くなった日（その日は含まない）。
「ある日 D の全件」= 初日 <= D かつ（終了日が空、または D < 終了日）。

Excel は CPU の数だけ並行して読み、日付の順に 1 日 1 トランザクションで入れる。
途中で止まっても、その日までは入ったまま。直して動かし直せば続きから入る。
"""

import hashlib
import json
import logging
import os
import sqlite3
from collections import defaultdict
from collections.abc import Mapping, Sequence
from concurrent.futures import Future, ProcessPoolExecutor
from contextlib import closing
from dataclasses import dataclass, field
from pathlib import Path

from comken.core.dates import date_in_name
from comken.exceptions import ComkenError

from src.columns import (
    FIRST_DAY_COLUMN,
    FIXED_COLUMNS,
    LAST_DAY_COLUMN,
    ROW_FINGERPRINT_COLUMN,
    YEAR_COLUMN,
    prepare_header,
)
from src.sheet import read_table

logger = logging.getLogger(__name__)

# 明細を入れる表の名前
TABLE_NAME = "明細"
# どの日まで入れたかを残す表
RECORD_TABLE = "取込記録"
# 年度の索引の名前。その年の今ある行を探すときの索引
INDEX_NAME = "明細_年度_終了日_行の指紋"
# 作り直し_BEGIN する日の索引の名前
FIRST_DAY_INDEX_NAME = "明細_初日"
# 取込記録の列の名前
DATE_COLUMN = "日付"
FINGERPRINT_COLUMN = "指紋"
ROW_COUNT_COLUMN = "行数"
# 日付の書き方
DATE_FORMAT = "%Y-%m-%d"
# SQLite の 1 つの表に置ける列数
MAX_COLUMNS = 2000
# 先読みするファイル数（読んだ内容をメモリに持ち続けないため）
# 同時に動かす本数。CPU の数より増やしても速くならない。メモリは 1 本で 110MB ほど（測った値。
# 先に読んだ分を親が持つので、余裕を見て 200MB とみる）使うので、
# 8GB の PC でも動くよう 16 本までにする。ほかの作業が重くなるときは 4 などに減らす
WORKER_COUNT = min(os.cpu_count() or 1, 16)
READ_AHEAD_FILES = WORKER_COUNT * 2


@dataclass(frozen=True)
class ReadSettings:
    """Excel の読み方の設定。指紋に入れて、変わったら作り直す。"""

    sheet_name: str
    header_row: int
    last_names: tuple[str, ...]
    rename_columns: dict[str, str | list[str]]


@dataclass(frozen=True)
class _ExcelFile:
    """その年の 1 つの Excel。"""

    relative_path: str
    path: Path
    date: str
    size: int
    mtime_ns: int


@dataclass(frozen=True)
class _ReadTask:
    """並行して読む Excel 1 個。"""

    relative_path: str
    path: Path
    sheet_name: str
    header_row: int
    last_names: tuple[str, ...]
    rename_columns: dict[str, str | list[str]]


@dataclass(frozen=True)
class _ReadResult:
    """Excel 1 個を読んだ結果。読めなかったときは reason に理由が入る。"""

    relative_path: str
    header: list[str] = field(default_factory=list)
    rows: list[list[str]] = field(default_factory=list)
    renamed: list[str] = field(default_factory=list)
    reason: str | None = None


@dataclass
class _DayRow:
    """その日の 1 行。どの Excel から来たかも一緒に持つ。"""

    relative_path: str
    header: list[str]
    values: list[str]


def load_years(
    years: Mapping[str, Mapping[str, Path]],
    settings: ReadSettings,
    database_path: Path,
) -> dict[str, int]:
    """年度ごとに Excel を SQLite の表「明細」に入れる。年度ごとの今ある行数を返す。

    ``years`` は 年度名 → {年度から見た Excel の相対パス: Excel のファイル}。
    """
    # 日付が無い Excel があれば、SQLite に触れる前に止まる
    days_by_year = {year: _group_by_date(year, files) for year, files in years.items()}
    database_path.parent.mkdir(parents=True, exist_ok=True)
    row_counts: dict[str, int] = {}
    # 付け替えが当たった見出しと、読んだ Excel の数（全体で集める）
    renamed: set[str] = set()
    read_count = 0
    # 1 つのファイルに並行して書くとロックで止まるので、書き込みは 1 つ
    with closing(sqlite3.connect(database_path, isolation_level=None)) as connection:
        check_not_old_database(connection, database_path)
        _create_record_table(connection)
        _create_detail_table(connection)
        # Excel の読み取りは並行で動かす（SQLite への書き込みはメインの Python だけ）
        with _ExcelReader(READ_AHEAD_FILES) as reader:
            for year, days in days_by_year.items():
                current_rows, year_renamed, year_read = _load_year(
                    connection, year, days, settings, reader
                )
                row_counts[year] = current_rows
                renamed.update(year_renamed)
                read_count += year_read
    _check_renamed(settings, renamed, read_count, sum(len(f) for f in years.values()))
    return row_counts


class _ExcelReader:
    """Excel を並行して読む。結果は予約した順に返す。

    先読みは ``window`` 個まで（読んだ内容をメモリに持ち続けないため）。
    読む Excel が 1 つも無いときは、子プロセスを起こさない。
    """

    def __init__(self, window: int) -> None:
        self._window = window
        self._executor: ProcessPoolExecutor | None = None
        self._tasks: list[_ReadTask] = []
        self._pending: list[Future[_ReadResult]] = []

    def __enter__(self) -> "_ExcelReader":
        return self

    def __exit__(self, *args: object) -> None:
        if self._executor is not None:
            self._executor.shutdown()
            self._executor = None

    def add(self, task: _ReadTask) -> None:
        """読む Excel を 1 つ予約する。"""
        self._tasks.append(task)
        self._fill()

    def take(self, count: int) -> list[_ReadResult]:
        """予約した Excel の結果を、予約した順に count 件返す。"""
        results: list[_ReadResult] = []
        for _ in range(count):
            future = self._pending.pop(0)
            results.append(future.result())
            self._fill()
        return results

    def _fill(self) -> None:
        """先読みの枠が空いたら、次の Excel を投入する。"""
        if not self._tasks:
            return
        if self._executor is None:
            self._executor = ProcessPoolExecutor(max_workers=WORKER_COUNT)
        while self._tasks and len(self._pending) < self._window:
            self._pending.append(self._executor.submit(_read_excel, self._tasks.pop(0)))


def _load_year(
    connection: sqlite3.Connection,
    year: str,
    days: Mapping[str, Sequence[_ExcelFile]],
    settings: ReadSettings,
    reader: _ExcelReader,
) -> tuple[int, set[str], int]:
    """1 年度の Excel を入れる。

    戻り値は（今ある行数・付け替えが当たった見出し・読んだ Excel の数）。
    """
    fingerprints = _day_fingerprints(days, settings)
    recorded = _read_records(connection, year)
    mismatch = _first_mismatch(days, recorded, fingerprints)

    if mismatch is None:
        # 食い違いが無いので、記録の最後の日より後ろにある新しい日だけ入れる
        target_days = [date for date in sorted(days) if date not in recorded]
        redone_days: list[str] = []
    else:
        # 食い違いの日より後ろは作り直す（読み方の設定を変えたときなど）
        target_days = [date for date in sorted(days) if date >= mismatch]
        redone_days = target_days
        _reset_from(connection, year, mismatch)
        logger.info("%s: %s から後ろを作り直します", year, mismatch)

    for date in target_days:
        for excel in days[date]:
            reader.add(
                _ReadTask(
                    relative_path=excel.relative_path,
                    path=excel.path,
                    sheet_name=settings.sheet_name,
                    header_row=settings.header_row,
                    last_names=settings.last_names,
                    rename_columns=settings.rename_columns,
                )
            )

    renamed: set[str] = set()
    read_count = 0
    for date in target_days:
        results = reader.take(len(days[date]))
        _check_read_results(results)
        for result in results:
            renamed.update(result.renamed)
        read_count += len(results)
        _insert_day(connection, year, date, results, fingerprints[date])

    current_rows = _current_row_count(connection, year)
    total_rows = _year_row_count(connection, year)
    if redone_days:
        logger.info(
            "%s: 入れた日 %d 日・やり直した日 %d 日（%s から）・今ある行 %d 行・明細の行 %d 行",
            year,
            len(target_days),
            len(redone_days),
            mismatch,
            current_rows,
            total_rows,
        )
    else:
        logger.info(
            "%s: 入れた日 %d 日・やり直した日 0 日・今ある行 %d 行・明細の行 %d 行",
            year,
            len(target_days),
            current_rows,
            total_rows,
        )
    return current_rows, renamed, read_count


def _group_by_date(year: str, files: Mapping[str, Path]) -> dict[str, list[_ExcelFile]]:
    """Excel を、日付ごとにまとめる。日付が無いファイルがあれば止まる。"""
    days: dict[str, list[_ExcelFile]] = defaultdict(list)
    no_date: list[str] = []
    for relative_path, path in files.items():
        date = _file_date(path)
        if not date:
            no_date.append(relative_path)
            continue
        stat = path.stat()
        days[date].append(
            _ExcelFile(
                relative_path=relative_path,
                path=path,
                date=date,
                size=stat.st_size,
                mtime_ns=stat.st_mtime_ns,
            )
        )
    if no_date:
        listed = "\n".join(f"  {year}/{name}" for name in sorted(no_date))
        raise ComkenError(
            f"ファイル名に日付が無い Excel が {len(no_date)} 件あります。"
            "日付が無いと「何日の全件か」が分からないため、入れません。\n"
            f"{listed}\n"
            "対処: ファイル名に日付を付けてください（例: 売上_20250401.xlsx）。"
        )
    for date in days:
        days[date].sort(key=lambda excel: excel.relative_path)
    return dict(days)


def _day_fingerprints(
    days: Mapping[str, Sequence[_ExcelFile]], settings: ReadSettings
) -> dict[str, str]:
    """日付ごとの指紋を求める（Excel の中身は読まず、ファイルの大きさと更新日時だけを見る）。"""
    fingerprints: dict[str, str] = {}
    for date, files in days.items():
        payload = {
            "files": [[excel.relative_path, excel.size, excel.mtime_ns] for excel in files],
            "settings": {
                "sheet_name": settings.sheet_name,
                "header_row": settings.header_row,
                "last_names": list(settings.last_names),
                "rename_columns": settings.rename_columns,
            },
        }
        text = json.dumps(payload, ensure_ascii=False, sort_keys=True)
        fingerprints[date] = hashlib.sha256(text.encode("utf-8")).hexdigest()
    return fingerprints


def _first_mismatch(
    days: Mapping[str, Sequence[_ExcelFile]],
    recorded: Mapping[str, str],
    fingerprints: Mapping[str, str],
) -> str | None:
    """フォルダの日付の並びと取込記録を比べ、食い違う最初の日を返す。

    食い違い =
    - 同じ日の Excel が指紋と違う（差し替えられた・読み方の設定を変えた）
    - 記録に無い日が記録の最後の日より前にある（途中の日を足した）
    - 記録にある日がフォルダから消えた
    """
    last_recorded = max(recorded) if recorded else None
    for date in sorted(set(days) | set(recorded)):
        if date in recorded and date in days:
            if recorded[date] != fingerprints[date]:
                return date
        elif date in days:
            if last_recorded is not None and date < last_recorded:
                return date
        else:
            return date
    return None


def _reset_from(connection: sqlite3.Connection, year: str, date: str) -> None:
    """date から後ろを作り直すために、明細と取込記録を元に戻す（1 つのトランザクション）。"""
    connection.execute("BEGIN")
    try:
        connection.execute(
            f"DELETE FROM {_quote(TABLE_NAME)} "
            f"WHERE {_quote(YEAR_COLUMN)} = ? AND {_quote(FIRST_DAY_COLUMN)} >= ?",
            (year, date),
        )
        connection.execute(
            f"UPDATE {_quote(TABLE_NAME)} SET {_quote(LAST_DAY_COLUMN)} = '' "
            f"WHERE {_quote(YEAR_COLUMN)} = ? AND {_quote(LAST_DAY_COLUMN)} >= ?",
            (year, date),
        )
        connection.execute(
            f"DELETE FROM {_quote(RECORD_TABLE)} "
            f"WHERE {_quote(YEAR_COLUMN)} = ? AND {_quote(DATE_COLUMN)} >= ?",
            (year, date),
        )
        connection.execute("COMMIT")
    except BaseException:
        if connection.in_transaction:
            connection.execute("ROLLBACK")
        raise


def _insert_day(
    connection: sqlite3.Connection,
    year: str,
    date: str,
    results: Sequence[_ReadResult],
    fingerprint: str,
) -> None:
    """1 日分の行を、表「明細」に入れる（1 日 1 トランザクション）。

    入れたあとは、その年の今ある行の数が、その日の全行数と同じか確かめる。
    違えば ROLLBACK して止まる。
    """
    current = _current_rows(connection, year)
    day_rows = _group_rows(results)
    total = sum(len(rows) for rows in day_rows.values())
    connection.execute("BEGIN")
    try:
        _prepare_columns(connection, year, results)
        added, closed = _apply_day(connection, year, date, current, day_rows)
        stored = _current_row_count(connection, year)
        if stored != total:
            raise ComkenError(
                f"{year} の {date} に入れた行数 {stored} が、その日の全行数 {total} と違います。\n"
                f"「{TABLE_NAME}」の {year} は {date} の前までしか入っていません。\n"
                "対処: Excel を確かめて、もう一度実行してください。"
            )
        _record_day(connection, year, date, fingerprint, total)
        connection.execute("COMMIT")
    except BaseException:
        if connection.in_transaction:
            connection.execute("ROLLBACK")
        raise
    logger.info(
        "%s %s: 全 %d 行、新しい行 %d、無くなった行 %d",
        year,
        date,
        total,
        added,
        closed,
    )


def _group_rows(results: Sequence[_ReadResult]) -> dict[str, list[_DayRow]]:
    """その日の行を、指紋ごとにまとめる。"""
    grouped: dict[str, list[_DayRow]] = defaultdict(list)
    for result in results:
        for values in result.rows:
            fingerprint = _row_fingerprint(result.header, values)
            grouped[fingerprint].append(
                _DayRow(relative_path=result.relative_path, header=result.header, values=values)
            )
    return dict(grouped)


def _apply_day(
    connection: sqlite3.Connection,
    year: str,
    date: str,
    current: Mapping[str, list[int]],
    day_rows: Mapping[str, list[_DayRow]],
) -> tuple[int, int]:
    """指紋ごとに、終了日を付ける行と、新しい行を分ける。

    同じ行が 1 日目に 1 つ・2 日目に 2 つあれば、1 行だけ足す。
    逆に 1 日目に 2 つ・2 日目に 1 つあれば、1 行だけ終了日を付ける。
    """
    # 見出し → 新しく入れる行。同じ見出しの行は 1 つの SQL でまとめて入れる（1 行ずつより速い）
    new_rows: dict[tuple[str, ...], list[tuple[str, ...]]] = defaultdict(list)
    # 終了日を付ける行の rowid
    closed_rowids: list[int] = []
    # 入れる行の順番が毎回同じになるように、その日の行から順に確かめる
    # （set で回すと順序が不定になり、行の並びが日によって変わる）
    for fingerprint in [*day_rows, *(key for key in current if key not in day_rows)]:
        rowids = current.get(fingerprint, [])
        rows = day_rows.get(fingerprint, [])
        if len(rows) > len(rowids):
            # 足りなかった分だけ、その日を初日として新しい行に入れる
            for row in rows[len(rowids) :]:
                new_rows[tuple(row.header)].append(
                    (year, date, "", row.relative_path, fingerprint, *row.values)
                )
        elif len(rows) < len(rowids):
            # 余った分だけ、その日が無くなったので終了日を付ける
            closed_rowids.extend(rowids[len(rows) :])
    for header, values in new_rows.items():
        connection.executemany(_insert_sql([*FIXED_COLUMNS, *header]), values)
    connection.executemany(
        f"UPDATE {_quote(TABLE_NAME)} SET {_quote(LAST_DAY_COLUMN)} = ? WHERE rowid = ?",
        [(date, rowid) for rowid in closed_rowids],
    )
    return sum(len(values) for values in new_rows.values()), len(closed_rowids)


def _prepare_columns(
    connection: sqlite3.Connection, year: str, results: Sequence[_ReadResult]
) -> None:
    """その日の Excel の列を、表に足す（上限を超えるなら先に止まる）。"""
    seen: list[list[str]] = []
    for result in results:
        if result.header in seen:
            continue
        seen.append(result.header)
        _check_column_limit(connection, year, [*FIXED_COLUMNS, *result.header])
        _add_columns(connection, result.header)


def _row_fingerprint(header: Sequence[str], values: Sequence[str]) -> str:
    """1 行の「指紋」を sha1 で求める。

    見出しと値の組で決める。値が空の列は比べない
    （列が 1 つ増えただけで、行が別物にならないようにするため）。
    """
    pairs = [[name, value] for name, value in zip(header, values, strict=True) if value]
    text = json.dumps(pairs, ensure_ascii=False, separators=(",", ":"))
    return hashlib.sha1(text.encode("utf-8")).hexdigest()


def _check_read_results(results: Sequence[_ReadResult]) -> None:
    """読めなかった Excel があれば、名前と理由を出して止まる。"""
    errors = [result for result in results if result.reason]
    if not errors:
        return
    listed = "\n".join(f"  {result.relative_path}: {result.reason}" for result in errors)
    raise ComkenError(
        f"読めない Excel が {len(errors)} 件あるため、その日は入れませんでした。\n"
        f"{listed}\n"
        "対処: 上の Excel を直して、もう一度実行してください（済んだ日は飛ばします）。"
    )


def _check_renamed(
    settings: ReadSettings, renamed: set[str], read_count: int, total_count: int
) -> None:
    """付け替えの指定が、どの Excel にも当たっていないなら止まる。

    検査は、**プロジェクト全体の Excel を読み終えたとき**だけする。
    一部の Excel しか読んでいないと、「その見出しの言い方が違う Excel がある」ことを
    「どの Excel にもない」と誤って判断してしまう
    （新しい日だけを足したときは、その日の Excel しか読まないため）。
    読み方の設定を変えたときは指紋が変わるためすべての年度が作り直され、
    全体を読み終えるので、この検査は設定を変えたときに効く。
    """
    if not total_count or read_count != total_count:
        return
    missing = [old_name for old_name in settings.rename_columns if old_name not in renamed]
    if not missing:
        return
    listed = "、".join(f"「{old_name}」" for old_name in missing)
    raise ComkenError(
        f"RENAME_COLUMNS に書いた見出し{listed}が、どの Excel にもありません。\n"
        "（読み込んだ Excel の見出しと比べました）\n"
        "対処: src/run.py の RENAME_COLUMNS を、Excel の見出しと同じ文字にしてください。"
    )


def check_not_old_database(connection: sqlite3.Connection, database_path: Path) -> None:
    """前の版で作った明細.sqlite なら、黙って壊さずに止まる。"""
    row = connection.execute(
        "SELECT 1 FROM sqlite_master WHERE type = 'view' AND name = ?", (TABLE_NAME,)
    ).fetchone()
    if row is not None:
        raise ComkenError(
            f"{database_path.name} の「{TABLE_NAME}」がビューとして残っています。\n"
            "対処: 前の版で作った output/明細.sqlite を消してから、もう一度実行してください。"
        )
    record_columns = _record_columns(connection)
    if record_columns and DATE_COLUMN not in record_columns:
        raise ComkenError(
            f"{database_path.name} の「{RECORD_TABLE}」が前の版の形です"
            f"（{DATE_COLUMN} の列がありません）。\n"
            "対処: 前の版で作った output/明細.sqlite を消してから、もう一度実行してください。"
        )
    detail_columns = _detail_columns(connection)
    if detail_columns and FIRST_DAY_COLUMN not in detail_columns:
        raise ComkenError(
            f"{database_path.name} の「{TABLE_NAME}」が前の版の形です"
            f"（{FIRST_DAY_COLUMN} の列がありません）。\n"
            "対処: 前の版で作った output/明細.sqlite を消してから、もう一度実行してください。"
        )


def _create_detail_table(connection: sqlite3.Connection) -> None:
    """明細の表と、索引を用意する。"""
    connection.execute(_create_table_sql(TABLE_NAME, FIXED_COLUMNS))
    # その年の今ある行を探すときの索引
    connection.execute(
        f"CREATE INDEX IF NOT EXISTS {_quote(INDEX_NAME)} "
        f"ON {_quote(TABLE_NAME)}"
        f"({_quote(YEAR_COLUMN)}, {_quote(LAST_DAY_COLUMN)}, {_quote(ROW_FINGERPRINT_COLUMN)})"
    )
    # 作り直しするとき、対象日から後ろの行を探すときの索引
    connection.execute(
        f"CREATE INDEX IF NOT EXISTS {_quote(FIRST_DAY_INDEX_NAME)} "
        f"ON {_quote(TABLE_NAME)}({_quote(FIRST_DAY_COLUMN)})"
    )


def _create_record_table(connection: sqlite3.Connection) -> None:
    """日ごとの指紋をしまう表を用意する。"""
    connection.execute(
        f"CREATE TABLE IF NOT EXISTS {_quote(RECORD_TABLE)} ("
        f"{_quote(YEAR_COLUMN)} TEXT, {_quote(DATE_COLUMN)} TEXT, "
        f"{_quote(FINGERPRINT_COLUMN)} TEXT, {_quote(ROW_COUNT_COLUMN)} INTEGER, "
        f"PRIMARY KEY ({_quote(YEAR_COLUMN)}, {_quote(DATE_COLUMN)}))"
    )


def _read_records(connection: sqlite3.Connection, year: str) -> dict[str, str]:
    """取込記録から、その年度の日付ごとの指紋を読む。"""
    rows = connection.execute(
        f"SELECT {_quote(DATE_COLUMN)}, {_quote(FINGERPRINT_COLUMN)} "
        f"FROM {_quote(RECORD_TABLE)} WHERE {_quote(YEAR_COLUMN)} = ?",
        (year,),
    ).fetchall()
    return {row[0]: row[1] for row in rows}


def _record_day(
    connection: sqlite3.Connection,
    year: str,
    date: str,
    fingerprint: str,
    row_count: int,
) -> None:
    """入れた 1 日を記録する（次に作り直さないため）。"""
    connection.execute(
        f"INSERT OR REPLACE INTO {_quote(RECORD_TABLE)} "
        f"({_quote(YEAR_COLUMN)}, {_quote(DATE_COLUMN)}, "
        f"{_quote(FINGERPRINT_COLUMN)}, {_quote(ROW_COUNT_COLUMN)}) VALUES (?, ?, ?, ?)",
        (year, date, fingerprint, row_count),
    )


def _current_rows(connection: sqlite3.Connection, year: str) -> dict[str, list[int]]:
    """その年の今ある行（終了日が空）を、指紋ごとに rowid のリストでまとめる。"""
    rows = connection.execute(
        f"SELECT rowid, {_quote(ROW_FINGERPRINT_COLUMN)} FROM {_quote(TABLE_NAME)} "
        f"WHERE {_quote(YEAR_COLUMN)} = ? AND {_quote(LAST_DAY_COLUMN)} = '' ORDER BY rowid",
        (year,),
    ).fetchall()
    grouped: dict[str, list[int]] = defaultdict(list)
    for rowid, fingerprint in rows:
        grouped[fingerprint].append(rowid)
    return dict(grouped)


def _current_row_count(connection: sqlite3.Connection, year: str) -> int:
    """表「明細」にある、その年の今ある行数。"""
    return connection.execute(
        f"SELECT COUNT(*) FROM {_quote(TABLE_NAME)} "
        f"WHERE {_quote(YEAR_COLUMN)} = ? AND {_quote(LAST_DAY_COLUMN)} = ''",
        (year,),
    ).fetchone()[0]


def _year_row_count(connection: sqlite3.Connection, year: str) -> int:
    """表「明細」にある、その年度の行数。"""
    return connection.execute(
        f"SELECT COUNT(*) FROM {_quote(TABLE_NAME)} WHERE {_quote(YEAR_COLUMN)} = ?", (year,)
    ).fetchone()[0]


def _check_column_limit(connection: sqlite3.Connection, year: str, columns: Sequence[str]) -> None:
    """表の今の列と今回の列を合わせた数が上限を超えると止まる。"""
    merged = _merged_columns(connection, columns)
    if len(merged) > MAX_COLUMNS:
        raise ComkenError(
            f"{year} の列が {len(merged)} 個あります。"
            f"SQLite で使えるのは {MAX_COLUMNS} 列までです。\n"
            "対処: Excel の列を減らすか、RENAME_COLUMNS で同じ列にまとめてください。"
        )


def _merged_columns(connection: sqlite3.Connection, columns: Sequence[str]) -> list[str]:
    """表の今の列と今回の列を合わせたもの（表の今の列が先）。"""
    merged = _detail_columns(connection)
    for name in columns:
        if name not in merged:
            merged.append(name)
    return merged


def _add_columns(connection: sqlite3.Connection, columns: Sequence[str]) -> None:
    """表に無い列を、右に足す。

    入れる前に足しておくと、前の年度の行はその列が空文字のまま残る。
    """
    existing = _detail_columns(connection)
    for name in columns:
        if name in existing:
            continue
        connection.execute(
            f"ALTER TABLE {_quote(TABLE_NAME)} ADD COLUMN {_quote(name)} TEXT DEFAULT ''"
        )
        existing.append(name)


def _detail_columns(connection: sqlite3.Connection) -> list[str]:
    """明細の表の列の名前を、並び順で返す（表が無ければ空）。"""
    return [row[1] for row in connection.execute(f"PRAGMA table_info({_quote(TABLE_NAME)})")]


def _record_columns(connection: sqlite3.Connection) -> list[str]:
    """取込記録の表の列の名前を、並び順で返す（表が無ければ空）。"""
    return [row[1] for row in connection.execute(f"PRAGMA table_info({_quote(RECORD_TABLE)})")]


def _create_table_sql(table_name: str, columns: Sequence[str]) -> str:
    """全部 TEXT の表を作る（無ければ作る）。

    数値や日付への変換はクエリで CAST する（Access の schema.ini と同じ考え）。
    """
    definitions = ", ".join(f"{_quote(name)} TEXT" for name in columns)
    return f"CREATE TABLE IF NOT EXISTS {_quote(table_name)} ({definitions})"


def _insert_sql(columns: Sequence[str]) -> str:
    """行を入れる SQL を作る。

    このファイルの列だけを名前に指定する。表にあってこのファイルに無い列は
    足したときの既定値（空文字）になる。
    """
    names = ", ".join(_quote(name) for name in columns)
    placeholders = ", ".join("?" for _ in columns)
    return f"INSERT INTO {_quote(TABLE_NAME)} ({names}) VALUES ({placeholders})"


def _quote(name: str) -> str:
    """SQL の識別子として使える形にする（中の " は "" に 2 倍にする）。"""
    return '"' + name.replace('"', '""') + '"'


def _file_date(path: Path) -> str:
    """Excel のファイル名の日付を YYYY-MM-DD で返す。日付が無ければ空文字。"""
    date = date_in_name(path.name)
    if date is None:
        return ""
    return date.strftime(DATE_FORMAT)


def _read_excel(task: _ReadTask) -> _ReadResult:
    """Excel 1 個を読む。読めなかったときは理由を持って返す（後でまとめて出すため）。"""
    try:
        header, rows = read_table(task.path, task.sheet_name, task.header_row, task.last_names)
        names, renamed = prepare_header(header, task.rename_columns, task.relative_path)
    except (ComkenError, OSError) as error:
        return _ReadResult(relative_path=task.relative_path, reason=str(error))
    return _ReadResult(
        relative_path=task.relative_path,
        header=names,
        rows=rows,
        renamed=renamed,
    )
