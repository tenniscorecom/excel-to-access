"""src/load.py — Excel ごとの CSV を SQLite の表「明細」に入れる。

Access には明細を入れられなくなった（2GB の制限）ので、明細は全部 SQLite に入れる。
全部の年度を 1 つの表「明細」に入れて、年度は「年度」列で見分ける。
同じ年度でも、Excel 1 ファイルごとに指紋を見て、増えた・変わった・消えたものだけ直す。
"""

import csv
import hashlib
import json
import logging
import sqlite3
from collections.abc import Iterator, Mapping, Sequence
from contextlib import closing
from dataclasses import dataclass
from pathlib import Path

from comken.core.dates import date_in_name
from comken.exceptions import ComkenError
from openpyxl.utils import get_column_letter

from src.convert import CSV_ENCODING, read_header
from src.sheet import normalize_name

logger = logging.getLogger(__name__)

# 明細を入れる表の名前。全部の年度をこの 1 つの表に入れて、年度列で見分ける
TABLE_NAME = "明細"
# 年度の索引の名前。年度と Excel を探す・消すときに全行を読まずに済むように作る
INDEX_NAME = "明細_年度_元のExcel"
# どの Excel をどこまで入れたかを残す表
RECORD_TABLE = "取込記録"
# 年度を見る列の名前。年度を消したり数えたりするときの目印に使う
YEAR_COLUMN = "年度"
# 元の Excel を見る列の名前。1 ファイルずつ入れるので、明細と取込記録を突き合わせる目印にする
EXCEL_COLUMN = "元のExcel"
# 指紋をしまう列の名前。入れ直さなくてよいか判断する目印にする
FINGERPRINT_COLUMN = "指紋"
# 行数をしまう列の名前。何行入れたかを記録する
ROW_COUNT_COLUMN = "行数"
# 表の最初に足す列。年度・ファイルの日付・元のExcel
FIXED_COLUMNS = (YEAR_COLUMN, "ファイルの日付", EXCEL_COLUMN)
# SQLite の 1 つの表に置ける列数（SQLite の既定の上限。先頭の 3 列も含む）
MAX_COLUMNS = 2000
# 1 回に入れる行数。まとめて入れるほど SQLite への書き込みが速い
INSERT_BATCH_SIZE = 10_000
# ファイルの日付の書き方
DATE_FORMAT = "%Y-%m-%d"


@dataclass(frozen=True)
class _FileRecord:
    """取込記録の 1 行（Excel 1 ファイル分）。"""

    fingerprint: str
    row_count: int


def load_years(
    years: Mapping[str, Mapping[str, Path]],
    rename_columns: Mapping[str, str | list[str]],
    database_path: Path,
) -> dict[str, int]:
    """年度ごとに、Excel ごとの CSV を SQLite の表「明細」に入れる。年度ごとの行数を返す。

    ``years`` は 年度名 → {年度から見た Excel の相対パス: Excel ごとの CSV}。
    """
    headers = _prepare_headers(years, rename_columns)
    database_path.parent.mkdir(parents=True, exist_ok=True)
    row_counts: dict[str, int] = {}
    # 1 つのファイルに並行して書くとロックで止まるので、年度は 1 つずつ順に入れる
    with closing(sqlite3.connect(database_path, isolation_level=None)) as connection:
        _check_not_old_view(connection, database_path)
        _check_not_old_record(connection, database_path)
        _create_record_table(connection)
        _create_detail_table(connection)
        for year, files in years.items():
            row_counts[year] = _load_year(connection, year, files, headers)
    return row_counts


def _check_not_old_view(connection: sqlite3.Connection, database_path: Path) -> None:
    """前の版で作ったビュー「明細」があれば、黙って壊さずに止まる。"""
    row = connection.execute(
        "SELECT 1 FROM sqlite_master WHERE type = 'view' AND name = ?", (TABLE_NAME,)
    ).fetchone()
    if row is not None:
        raise ComkenError(
            f"{database_path.name} の「{TABLE_NAME}」がビューとして残っています。\n"
            "対処: 前の版で作った output/明細.sqlite を消してから、もう一度実行してください。"
        )


def _check_not_old_record(connection: sqlite3.Connection, database_path: Path) -> None:
    """前の版で作った取込記録（年度ごとの記録）なら、黙って壊さずに止まる。"""
    columns = _record_columns(connection)
    if columns and EXCEL_COLUMN not in columns:
        raise ComkenError(
            f"{database_path.name} の「{RECORD_TABLE}」が前の版の形です"
            f"（{EXCEL_COLUMN} の列がありません）。\n"
            "対処: 前の版で作った output/明細.sqlite を消してから、もう一度実行してください。"
        )


def _create_detail_table(connection: sqlite3.Connection) -> None:
    """明細の表と、年度と Excel を見るための索引を用意する。"""
    connection.execute(_create_table_sql(TABLE_NAME, FIXED_COLUMNS))
    # Excel 1 ファイル分の行を探したり消したりするときに全行を読まずに済むように索引を張る
    connection.execute(
        f"CREATE INDEX IF NOT EXISTS {_quote(INDEX_NAME)} "
        f"ON {_quote(TABLE_NAME)}({_quote(YEAR_COLUMN)}, {_quote(EXCEL_COLUMN)})"
    )


def _create_record_table(connection: sqlite3.Connection) -> None:
    """Excel ごとの指紋をしまう表を用意する。"""
    connection.execute(
        f"CREATE TABLE IF NOT EXISTS {_quote(RECORD_TABLE)} ("
        f"{_quote(YEAR_COLUMN)} TEXT, {_quote(EXCEL_COLUMN)} TEXT, "
        f"{_quote(FINGERPRINT_COLUMN)} TEXT, {_quote(ROW_COUNT_COLUMN)} INTEGER, "
        f"PRIMARY KEY ({_quote(YEAR_COLUMN)}, {_quote(EXCEL_COLUMN)}))"
    )


def _prepare_headers(
    years: Mapping[str, Mapping[str, Path]], rename_columns: Mapping[str, str | list[str]]
) -> dict[Path, list[str]]:
    """全部の CSV の見出しを読み、付け替え・番号付け・検査まで終える。"""
    csv_paths = [path for files in years.values() for path in files.values()]
    old_headers = {path: read_header(path) for path in csv_paths}
    _report_last_columns(old_headers)
    # 付け替えた後の名前を、次の行の付け替えで探さないよう、元の見出しとは別に持つ
    headers = {path: list(names) for path, names in old_headers.items()}
    for old_name, new_names in rename_columns.items():
        # 1 つだけのときも、1 個の並びとして同じように扱う
        new_names = [new_names] if isinstance(new_names, str) else new_names
        _rename(headers, old_headers, old_name, new_names)
    headers = {path: _number_same_names(names) for path, names in headers.items()}
    _check_blank_names(headers)
    _check_fixed_columns(headers)
    _warn_no_date(csv_paths)
    return headers


def _load_year(
    connection: sqlite3.Connection,
    year: str,
    files: Mapping[str, Path],
    headers: Mapping[Path, list[str]],
) -> int:
    """1 年度の行を表「明細」に入れる。1 ファイルずつ直して、合計行数を返す。"""
    # 年度の中で順番を固定する（列の並びと行の並びが毎回同じになるように）
    ordered = [(relative_path, files[relative_path]) for relative_path in sorted(files)]
    _warn_partial_columns({path: headers[path] for _, path in ordered})
    records = _read_records(connection, year)
    added = 0
    reloaded = 0
    deleted = 0
    unchanged = 0

    # フォルダから消えた Excel は、明細からも記録からも消す
    for relative_path in sorted(records):
        if relative_path in files:
            continue
        _delete_file(connection, year, relative_path)
        deleted += 1
        logger.info("%s の %s はフォルダに無いので明細から消しました", year, relative_path)

    for relative_path, csv_path in ordered:
        names = headers[csv_path]
        fingerprint = _fingerprint(csv_path, names)
        record = records.get(relative_path)
        if record is not None and _is_unchanged(
            connection, year, relative_path, record, fingerprint
        ):
            unchanged += 1
            continue
        _check_column_limit(connection, year, [*FIXED_COLUMNS, *names])
        row_count = _load_file(connection, year, relative_path, csv_path, names, fingerprint)
        if record is None:
            added += 1
            logger.info("%s の %s を入れました: %d 行", year, relative_path, row_count)
        else:
            reloaded += 1
            logger.info("%s の %s を入れ直しました: %d 行", year, relative_path, row_count)

    total = _year_row_count(connection, year)
    logger.info(
        "%s: 追加 %d 件・入れ直し %d 件・削除 %d 件・変わらず %d 件、明細は合計 %d 行",
        year,
        added,
        reloaded,
        deleted,
        unchanged,
        total,
    )
    return total


def _is_unchanged(
    connection: sqlite3.Connection,
    year: str,
    relative_path: str,
    record: _FileRecord,
    fingerprint: str,
) -> bool:
    """指紋が同じで、明細にも入れたとおりの行があれば、入れ直さなくてよい。"""
    if record.fingerprint != fingerprint:
        return False
    return _file_row_count(connection, year, relative_path) == record.row_count


def _delete_file(connection: sqlite3.Connection, year: str, relative_path: str) -> None:
    """フォルダから消えた Excel の行と記録を消す。"""
    connection.execute("BEGIN")
    try:
        connection.execute(
            f"DELETE FROM {_quote(TABLE_NAME)} "
            f"WHERE {_quote(YEAR_COLUMN)} = ? AND {_quote(EXCEL_COLUMN)} = ?",
            (year, relative_path),
        )
        connection.execute(
            f"DELETE FROM {_quote(RECORD_TABLE)} "
            f"WHERE {_quote(YEAR_COLUMN)} = ? AND {_quote(EXCEL_COLUMN)} = ?",
            (year, relative_path),
        )
        connection.execute("COMMIT")
    except BaseException:
        if connection.in_transaction:
            connection.execute("ROLLBACK")
        raise


def _load_file(
    connection: sqlite3.Connection,
    year: str,
    relative_path: str,
    csv_path: Path,
    names: Sequence[str],
    fingerprint: str,
) -> int:
    """Excel 1 ファイルの行を表「明細」に入れ直す。入れた行数を返す。

    1 ファイル 1 トランザクション。途中で止まったときは、そのファイルは前の中身のまま残る
    （記録も前のままなので、直して動かし直せば、そのファイルから入れ直される）。
    """
    columns = [*FIXED_COLUMNS, *names]
    connection.execute("BEGIN")
    try:
        # 前に入っていたこのファイルの行を消す
        connection.execute(
            f"DELETE FROM {_quote(TABLE_NAME)} "
            f"WHERE {_quote(YEAR_COLUMN)} = ? AND {_quote(EXCEL_COLUMN)} = ?",
            (year, relative_path),
        )
        # 今回から出た列は表の右に足す
        _add_columns(connection, names)
        read_count = _insert_rows(
            connection,
            _insert_sql(columns),
            _iter_file_rows(year, relative_path, csv_path, names),
        )
        stored = _file_row_count(connection, year, relative_path)
        if stored != read_count:
            raise ComkenError(
                f"{relative_path} に入れた行数 {stored} が、CSV の行数 {read_count} と違います。\n"
                f"「{TABLE_NAME}」の {year} の {relative_path} は前のままです。\n"
                "対処: Excel を確かめて、もう一度実行してください。"
            )
        _record_load(connection, year, relative_path, fingerprint, read_count)
        connection.execute("COMMIT")
    except BaseException:
        if connection.in_transaction:
            connection.execute("ROLLBACK")
        raise
    return read_count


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
    merged = _table_columns(connection)
    for name in columns:
        if name not in merged:
            merged.append(name)
    return merged


def _add_columns(connection: sqlite3.Connection, columns: Sequence[str]) -> None:
    """表に無い列を、右に足す。

    入れる前に足しておくと、前の年度の行はその列が空文字のまま残る
    （今まで、年度ごとに表を分けていたときと同じ結果）。
    """
    existing = _table_columns(connection)
    for name in columns:
        if name in existing:
            continue
        connection.execute(
            f"ALTER TABLE {_quote(TABLE_NAME)} ADD COLUMN {_quote(name)} TEXT DEFAULT ''"
        )
        existing.append(name)


def _insert_rows(
    connection: sqlite3.Connection, insert_sql: str, rows: Iterator[tuple[str, ...]]
) -> int:
    """行を 1 万行ずつ入れる。CSV から読んだ行数を返す。"""
    count = 0
    batch: list[tuple[str, ...]] = []
    for row in rows:
        batch.append(row)
        count += 1
        if len(batch) >= INSERT_BATCH_SIZE:
            connection.executemany(insert_sql, batch)
            batch = []
    if batch:
        connection.executemany(insert_sql, batch)
    return count


def _iter_file_rows(
    year: str, relative_path: str, csv_path: Path, names: Sequence[str]
) -> Iterator[tuple[str, ...]]:
    """表に入れる行を CSV から読み出す。先頭に 3 列（年度・ファイルの日付・元のExcel）を足す。"""
    file_date = _file_date(csv_path)
    for row in _iter_rows(csv_path, list(names), list(names)):
        yield (year, file_date, relative_path, *row)


def _iter_rows(path: Path, names: list[str], columns: list[str]) -> Iterator[list[str]]:
    # 列の並びや数が違う Excel もあるので、見出しの名前で合わせる
    order = [names.index(column) if column in names else None for column in columns]
    with path.open(encoding=CSV_ENCODING, newline="") as file:
        reader = csv.reader(file)
        next(reader)
        for row in reader:
            kept = ["" if index is None else row[index] for index in order]
            yield kept


def _fingerprint(csv_path: Path, names: Sequence[str]) -> str:
    """Excel 1 ファイルの「指紋」を sha256 で求める。

    CSV の（大きさ・更新日時）と、付け替え・番号付けの後のこのファイルの見出しを
    JSON にして sha256 する。ほかのファイルの列が増えても、このファイルの行は変わらないので
    入れ直さない。RENAME_COLUMNS を直してこのファイルの見出しが変われば入れ直す。
    """
    stat = csv_path.stat()
    payload = {
        "size": stat.st_size,
        "mtime_ns": stat.st_mtime_ns,
        "header": list(names),
    }
    text = json.dumps(payload, ensure_ascii=False, sort_keys=True)
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def _read_records(connection: sqlite3.Connection, year: str) -> dict[str, _FileRecord]:
    """取込記録から、その年度にある Excel ごとの記録を読む。"""
    rows = connection.execute(
        f"SELECT {_quote(EXCEL_COLUMN)}, {_quote(FINGERPRINT_COLUMN)}, {_quote(ROW_COUNT_COLUMN)} "
        f"FROM {_quote(RECORD_TABLE)} WHERE {_quote(YEAR_COLUMN)} = ?",
        (year,),
    ).fetchall()
    return {row[0]: _FileRecord(fingerprint=row[1], row_count=row[2]) for row in rows}


def _record_load(
    connection: sqlite3.Connection,
    year: str,
    relative_path: str,
    fingerprint: str,
    row_count: int,
) -> None:
    """入れた Excel 1 ファイルを記録する（次に入れ直さないため）。"""
    connection.execute(
        f"INSERT OR REPLACE INTO {_quote(RECORD_TABLE)} "
        f"({_quote(YEAR_COLUMN)}, {_quote(EXCEL_COLUMN)}, "
        f"{_quote(FINGERPRINT_COLUMN)}, {_quote(ROW_COUNT_COLUMN)}) VALUES (?, ?, ?, ?)",
        (year, relative_path, fingerprint, row_count),
    )


def _year_row_count(connection: sqlite3.Connection, year: str) -> int:
    """表「明細」にある、その年度の行数。"""
    return connection.execute(
        f"SELECT COUNT(*) FROM {_quote(TABLE_NAME)} WHERE {_quote(YEAR_COLUMN)} = ?", (year,)
    ).fetchone()[0]


def _file_row_count(connection: sqlite3.Connection, year: str, relative_path: str) -> int:
    """表「明細」にある、その年度・その Excel の行数。"""
    return connection.execute(
        f"SELECT COUNT(*) FROM {_quote(TABLE_NAME)} "
        f"WHERE {_quote(YEAR_COLUMN)} = ? AND {_quote(EXCEL_COLUMN)} = ?",
        (year, relative_path),
    ).fetchone()[0]


def _table_columns(connection: sqlite3.Connection) -> list[str]:
    """表の今の列の名前を、並び順で返す。"""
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


def _file_date(csv_path: Path) -> str:
    """Excel のファイル名の日付を YYYY-MM-DD で返す。日付が無ければ空文字。"""
    date = date_in_name(csv_path.name)
    if date is None:
        return ""
    return date.strftime(DATE_FORMAT)


def _warn_no_date(csv_paths: Sequence[Path]) -> None:
    """ファイル名に日付が無い Excel を知らせる。"""
    names = [path.stem for path in csv_paths if not _file_date(path)]
    if names:
        logger.warning(
            "ファイル名に日付が無い Excel が %d 件あり、ファイルの日付を空にしました: %s",
            len(names),
            names,
        )


def _report_last_columns(headers: dict[Path, list[str]]) -> None:
    """どの列まで読んだかをログに出す。"""
    # 最後の列の記号 → そこまで読んだ Excel の名前
    excel_names: dict[str, list[str]] = {}
    for path, names in headers.items():
        excel_names.setdefault(get_column_letter(len(names)), []).append(path.stem)
    for letter, names in excel_names.items():
        logger.info("%s 列まで読んだ Excel: %d 件（%s など）", letter, len(names), names[0])


def _rename(
    headers: dict[Path, list[str]],
    old_headers: dict[Path, list[str]],
    old_name: str,
    new_names: list[str],
) -> None:
    """元の見出しが ``old_name`` の列を、左から順に ``new_names`` の名前にする。"""
    # 見出しの数が合わなかった Excel の名前と、その数
    mismatched: list[str] = []
    renamed_count = 0
    for path, names in old_headers.items():
        positions = [
            index
            for index, name in enumerate(names)
            if normalize_name(name) == normalize_name(old_name)
        ]
        if len(positions) == len(new_names):
            for index, new_name in zip(positions, new_names, strict=True):
                headers[path][index] = new_name
            renamed_count += 1
        elif positions:
            mismatched.append(f"{path.stem}（{len(positions)} 個）")
    if not renamed_count and not mismatched:
        raise ComkenError(
            f"RENAME_COLUMNS に書いた見出し「{old_name}」が、どの Excel にもありません。\n"
            "対処: src/constants.py の RENAME_COLUMNS を、Excel の見出しと同じ文字にしてください。"
        )
    logger.info("見出し「%s」を %s に変えた Excel: %d 件", old_name, new_names, renamed_count)
    if mismatched:
        # 1 個しか無いときに左から当てはめると、日付の列に「判定」と付けてしまうことがある
        logger.warning(
            "見出し「%s」が %d 個ではない Excel が %d 件あり、付け替えませんでした: %s",
            old_name,
            len(new_names),
            len(mismatched),
            "、".join(mismatched),
        )


def _number_same_names(old_names: list[str]) -> list[str]:
    """同じ見出しを、左から「金額」「金額_2」「金額_3」にする。"""
    names: list[str] = []
    for old_name in old_names:
        name, count = old_name, 1
        while name and name in names:
            count += 1
            name = f"{old_name}_{count}"
        names.append(name)
    return names


def _check_blank_names(headers: Mapping[Path, list[str]]) -> None:
    # 見出しの無い列は、列名にならない
    errors = []
    for path, names in headers.items():
        blanks = [get_column_letter(number) for number, name in enumerate(names, 1) if not name]
        if blanks:
            errors.append(f"{path.stem}: {', '.join(blanks)} 列")
    if errors:
        raise ComkenError(
            "見出しが空の列があります。\n"
            + "\n".join(errors)
            + '\n対処: src/constants.py の RENAME_COLUMNS に、\'"": "付けたい名前"\' のように'
            "書いて名前を付けてください。"
        )


def _check_fixed_columns(headers: Mapping[Path, list[str]]) -> None:
    """先頭に足す列と同じ見出しがあると、表の列が重複してしまう。"""
    for path, names in headers.items():
        found = [name for name in FIXED_COLUMNS if name in names]
        if found:
            raise ComkenError(
                f"{path.stem} の見出しに {found} があります。\n"
                "対処: src/constants.py の RENAME_COLUMNS で、名前を変えてください。"
            )


def _warn_partial_columns(headers: Mapping[Path, list[str]]) -> None:
    """一部の Excel にしか無い列を知らせる（その列が無い Excel の行は空欄になる）。"""
    # 見出し → その見出しがある Excel の名前
    excel_names: dict[str, list[str]] = {}
    for path, names in headers.items():
        for column in names:
            excel_names.setdefault(column, []).append(path.stem)
    # 見出しの名前が変わると 2 つの列に分かれるので、一部の Excel にしか無い列を知らせる
    for column, names in excel_names.items():
        if len(names) < len(headers):
            logger.warning(
                "列「%s」があるのは %d 件中 %d 件の Excel だけです（%s から %s まで）。"
                "無い Excel の行は空欄にしました",
                column,
                len(headers),
                len(names),
                names[0],
                names[-1],
            )
