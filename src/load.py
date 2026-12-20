"""src/load.py — Excel ごとの CSV を SQLite の年度ごとの表に入れる。

Access には明細を入れられなくなった（2GB の制限）ので、明細は全部 SQLite に入れる。
年度ごとに 1 つの表（明細_2025年度など）を作り、全部の年度をつないだビュー「明細」を毎回作り直す。
同じ年度でも、CSV と見出しが変わってなければ入れ直さない（指紋で判断する）。
"""

import csv
import hashlib
import json
import logging
import sqlite3
from collections.abc import Iterator, Mapping, Sequence
from contextlib import closing
from pathlib import Path

from comken.core.dates import date_in_name
from comken.exceptions import ComkenError
from openpyxl.utils import get_column_letter

from src.convert import CSV_ENCODING, read_header
from src.sheet import normalize_name

logger = logging.getLogger(__name__)

# 年度ごとの表の名前の前置き。「明細_」で始まる表をビュー「明細」に入れる
TABLE_PREFIX = "明細_"
# 全部の年度をつないだビューの名前
VIEW_NAME = "明細"
# どの年度をどこまで入れたかを残す表
RECORD_TABLE = "取込記録"
# 表の最初に足す列。年度・ファイルの日付・元のExcel
FIXED_COLUMNS = ("年度", "ファイルの日付", "元のExcel")
# SQLite の 1 つの表に置ける列数（SQLite の既定の上限。先頭の 3 列も含む）
MAX_COLUMNS = 2000
# 1 回に入れる行数。まとめて入れるほど SQLite への書き込みが速い
INSERT_BATCH_SIZE = 10_000
# ファイルの日付の書き方
DATE_FORMAT = "%Y-%m-%d"


def load_years(
    years: Mapping[str, Mapping[str, Path]],
    rename_columns: Mapping[str, str | list[str]],
    database_path: Path,
) -> dict[str, int]:
    """年度ごとに、Excel ごとの CSV を SQLite の表に入れる。入れた行数を返す。

    ``years`` は 年度名 → {年度から見た Excel の相対パス: Excel ごとの CSV}。
    """
    headers = _prepare_headers(years, rename_columns)
    database_path.parent.mkdir(parents=True, exist_ok=True)
    row_counts: dict[str, int] = {}
    # 1 つのファイルに並行して書くとロックで止まるので、年度は 1 つずつ順に入れる
    with closing(sqlite3.connect(database_path, isolation_level=None)) as connection:
        _create_record_table(connection)
        for year, files in years.items():
            row_counts[year] = _load_year(connection, year, files, headers)
    return row_counts


def create_view(database_path: Path) -> None:
    """全部の年度の表をつないだビュー「明細」を作り直す。"""
    with closing(sqlite3.connect(database_path, isolation_level=None)) as connection:
        tables = _detail_tables(connection)
        if not tables:
            logger.info("年度ごとの表が無いので、ビュー「%s」は作りません", VIEW_NAME)
            return
        columns: list[str] = []
        table_columns: dict[str, list[str]] = {}
        for table in tables:
            names = [row[1] for row in connection.execute(f"PRAGMA table_info({_quote(table)})")]
            table_columns[table] = names
            for name in names:
                if name not in columns:
                    columns.append(name)
        selects = [
            "SELECT "
            + ", ".join(_select_columns(table_columns[table], columns))
            + f" FROM {_quote(table)}"
            for table in tables
        ]
        connection.execute(f"DROP VIEW IF EXISTS {_quote(VIEW_NAME)}")
        connection.execute(f"CREATE VIEW {_quote(VIEW_NAME)} AS {' UNION ALL '.join(selects)}")
    logger.info("ビュー「%s」を作り直しました（%d 年度の表）", VIEW_NAME, len(tables))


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
    """1 年度の表を作り、行を全部入れて、行数を返す。"""
    # 年度の中で順番を固定する（列の並びと行の並びが毎回同じになるように）
    ordered = [(relative_path, files[relative_path]) for relative_path in sorted(files)]
    columns = _collect_columns({path: headers[path] for _, path in ordered})
    all_columns = [*FIXED_COLUMNS, *columns]
    if len(all_columns) > MAX_COLUMNS:
        raise ComkenError(
            f"{year} の列が {len(all_columns)} 個あります。"
            f"SQLite で使えるのは {MAX_COLUMNS} 列までです。\n"
            "対処: Excel の列を減らすか、RENAME_COLUMNS で同じ列にまとめてください。"
        )
    table_name = TABLE_PREFIX + year
    fingerprint = _fingerprint(ordered, headers, columns)
    if _is_loaded(connection, year, fingerprint):
        logger.info("%s は変わっていないので入れ直しません", year)
        return _loaded_count(connection, year)
    row_count = _write_table(
        connection,
        table_name,
        all_columns,
        _iter_year_rows(year, ordered, headers, columns),
    )
    _record_load(connection, year, fingerprint, row_count)
    logger.info("%s を入れました: %d 行", year, row_count)
    return row_count


def _write_table(
    connection: sqlite3.Connection,
    table_name: str,
    columns: Sequence[str],
    rows: Iterator[tuple[str, ...]],
) -> int:
    """表を作り、行を全部入れて、入った行数を返す。"""
    # 古い表は先に落とす。1 つの表から DELETE すると、消す行の分だけ
    # ジャーナル（一時ファイル）が膨らむ（1 年度で 10GB ほど）ため、表ごと作り直す
    connection.execute(f"DROP TABLE IF EXISTS {_quote(table_name)}")
    connection.execute("BEGIN")
    try:
        connection.execute(_create_table_sql(table_name, columns))
        read_count = _insert_rows(connection, _insert_sql(table_name, columns), rows)
        connection.execute("COMMIT")
    except BaseException:
        if connection.in_transaction:
            connection.execute("ROLLBACK")
        raise
    stored = connection.execute(f"SELECT COUNT(*) FROM {_quote(table_name)}").fetchone()[0]
    if stored != read_count:
        raise ComkenError(
            f"{table_name} に入れた行数 {stored} が、CSV の行数 {read_count} と違います。"
            f"「{table_name}」は正しくないので、使わないでください。"
        )
    return read_count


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


def _iter_year_rows(
    year: str,
    ordered: Sequence[tuple[str, Path]],
    headers: Mapping[Path, list[str]],
    columns: list[str],
) -> Iterator[tuple[str, ...]]:
    """表に入れる行を CSV から読み出す。先頭に 3 列（年度・ファイルの日付・元のExcel）を足す。"""
    for relative_path, csv_path in ordered:
        file_date = _file_date(csv_path)
        names = headers[csv_path]
        for row in _iter_rows(csv_path, names, columns):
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


def _fingerprint(
    ordered: Sequence[tuple[str, Path]],
    headers: Mapping[Path, list[str]],
    columns: Sequence[str],
) -> str:
    """年度ごとの「指紋」を sha256 で求める。

    CSV の（相対パス・大きさ・更新日時）と、付け替えの後の見出しと、列の並びを
    JSON にして sha256 する。どれか 1 つでも変われば指紋が変わるので入れ直す。
    """
    payload = {
        "files": [
            [relative_path, path.stat().st_size, path.stat().st_mtime_ns]
            for relative_path, path in ordered
        ],
        "headers": {relative_path: headers[path] for relative_path, path in ordered},
        "columns": list(columns),
    }
    text = json.dumps(payload, ensure_ascii=False, sort_keys=True)
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def _is_loaded(connection: sqlite3.Connection, year: str, fingerprint: str) -> bool:
    """指紋が同じで表もあれば、入れ直さなくてよい。"""
    row = connection.execute(
        f"SELECT 指紋 FROM {_quote(RECORD_TABLE)} WHERE 年度 = ?", (year,)
    ).fetchone()
    if row is None or row[0] != fingerprint:
        return False
    return _table_exists(connection, TABLE_PREFIX + year)


def _loaded_count(connection: sqlite3.Connection, year: str) -> int:
    """入れ直さなかった年度の行数（前回のときの行数）。"""
    row = connection.execute(
        f"SELECT 行数 FROM {_quote(RECORD_TABLE)} WHERE 年度 = ?", (year,)
    ).fetchone()
    return row[0] if row else 0


def _record_load(
    connection: sqlite3.Connection, year: str, fingerprint: str, row_count: int
) -> None:
    """入れた年度を記録する（次に入れ直さないため）。"""
    connection.execute(
        f"INSERT OR REPLACE INTO {_quote(RECORD_TABLE)} (年度, 指紋, 行数) VALUES (?, ?, ?)",
        (year, fingerprint, row_count),
    )


def _create_record_table(connection: sqlite3.Connection) -> None:
    """指紋をしまう表を用意する。"""
    connection.execute(
        f"CREATE TABLE IF NOT EXISTS {_quote(RECORD_TABLE)} ("
        '"年度" TEXT PRIMARY KEY, "指紋" TEXT, "行数" INTEGER)'
    )


def _table_exists(connection: sqlite3.Connection, name: str) -> bool:
    """表があるか調べる。"""
    row = connection.execute(
        "SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = ?", (name,)
    ).fetchone()
    return row is not None


def _detail_tables(connection: sqlite3.Connection) -> list[str]:
    """年度ごとの表の名前を、表の名前の順に返す。"""
    names = [
        row[0] for row in connection.execute("SELECT name FROM sqlite_master WHERE type = 'table'")
    ]
    return sorted(name for name in names if name.startswith(TABLE_PREFIX))


def _select_columns(table_names: Sequence[str], columns: Sequence[str]) -> list[str]:
    """表に無い列は空文字で埋める（ビューの列を揃えるため）。"""
    return [_quote(name) if name in table_names else f"'' AS {_quote(name)}" for name in columns]


def _create_table_sql(table_name: str, columns: Sequence[str]) -> str:
    """全部 TEXT の表を作る。

    数値や日付への変換はクエリで CAST する（Access の schema.ini と同じ考え）。
    """
    definitions = ", ".join(f"{_quote(name)} TEXT" for name in columns)
    return f"CREATE TABLE {_quote(table_name)} ({definitions})"


def _insert_sql(table_name: str, columns: Sequence[str]) -> str:
    """行を入れる SQL を作る。"""
    names = ", ".join(_quote(name) for name in columns)
    placeholders = ", ".join("?" for _ in columns)
    return f"INSERT INTO {_quote(table_name)} ({names}) VALUES ({placeholders})"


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


def _collect_columns(headers: Mapping[Path, list[str]]) -> list[str]:
    """全部の Excel の見出しを集める。途中から出てきた列は右端に足す。"""
    # 見出し → その見出しがある Excel の名前。初めて出た順に並ぶ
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
    return list(excel_names)
