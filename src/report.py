"""src/report.py — 対象日ごとの全件を集計し、集計.xlsx に書く。

会社の PC では SQLite を見る道具を入れられないので、集計の結果は Excel に出す。
.sql は queries/ に置く（Python には書かない）。1 つの .sql が 1 シートになる。

対象日ごとに「その日の全件」を一時表「対象日の明細」にして、
tables/ の .sql で判定の列を足した表を作り、queries/ の .sql を実行する。
"""

import datetime
import logging
import re
import sqlite3
from collections.abc import Sequence
from contextlib import closing
from dataclasses import dataclass
from pathlib import Path

from comken.core.files import atomic_write
from comken.exceptions import ComkenError
from openpyxl import Workbook
from openpyxl.worksheet._write_only import WriteOnlyWorksheet

from src.load import check_not_old_database

logger = logging.getLogger(__name__)

# Excel の 1 シートに置ける行数（1 行目は列名）
EXCEL_MAX_ROWS = 1_048_576
# 一時表「対象日の明細」の名前
TARGET_TABLE = "対象日の明細"
# tables/ の .sql が作る表の名前として使えないのは、
# 「明細」・「取込記録」・「対象日の明細」と同じ名前と、sqlite_ で始まる名前だけ
# （sqlite_ で始まる名前は SQLite が内部用。明細_判定 のように違う名前なら使える）
FORBIDDEN_TABLE_NAMES = ("明細", "取込記録", TARGET_TABLE)
# 対象日の書き方（YYYY-MM-DD）
DATE_PATTERN = re.compile(r"\d{4}-\d{2}-\d{2}")


@dataclass(frozen=True)
class _Target:
    """対象日 1 つ。基準日は、その日以前で一番新しい日。"""

    date: str
    base_date: str
    year: str


def write_reports(
    query_folder: Path,
    table_query_folder: Path,
    result_path: Path,
    database_path: Path,
    target_dates: str | list[str],
) -> None:
    """queries/ の .sql を 1 つずつ実行し、集計.xlsx の 1 シートずつに書く。"""
    sql_paths = sorted(query_folder.glob("*.sql"))
    if not sql_paths:
        logger.info("queries に .sql が無いので、集計は作りません")
        return

    result_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook(write_only=True)
    try:
        with closing(sqlite3.connect(database_path)) as connection:
            check_not_old_database(connection, database_path)
            targets = _resolve_targets(connection, target_dates)
            table_paths = _table_sql_paths(table_query_folder)
            _write_sheets(workbook, connection, sql_paths, table_paths, targets)
        if not workbook.sheetnames:
            logger.info("対象日が見つからなかったため、集計は作りません")
            return
        # 書いている途中で落ちても、前の集計.xlsx が壊れないように一時ファイルへ書く
        with atomic_write(result_path) as temp_path:
            workbook.save(temp_path)
    except PermissionError as error:
        raise ComkenError(
            f"集計を書き込めませんでした: {result_path}\n"
            "対処: 集計.xlsx を Excel で開いている場合は、閉じてからもう一度実行してください。"
        ) from error
    finally:
        # 途中で止まったときに、書き込み途中のシートの一時ファイルを残さない
        _close_sheets(workbook)
    logger.info("集計を %d シート書きました: %s", len(workbook.sheetnames), result_path.name)


def _resolve_targets(
    connection: sqlite3.Connection, target_dates: str | list[str]
) -> list[_Target]:
    """対象日ごとに、基準日（その日以前で一番新しい日）と年度を付ける。"""
    records = _read_records(connection)
    dates = _parse_target_dates(target_dates)
    if not dates:
        if not records:
            raise ComkenError(
                "明細が 1 日も入っていません。\n"
                "対処: 先に `python main.py load` を動かしてください。"
            )
        dates = [max(day for _, day in records)]
        logger.info("対象日の指定が無いので、入っている一番新しい日 %s を使います", dates[0])

    targets: list[_Target] = []
    for date in dates:
        base = _base_day(records, date)
        if base is None:
            logger.warning("対象日 %s 以前には 1 日も入っていません。この対象日は飛ばします", date)
            continue
        base_date, year = base
        if base_date != date:
            logger.info("対象日 %s には %s の全件を使います", date, base_date)
        targets.append(_Target(date=date, base_date=base_date, year=year))
    return targets


def _parse_target_dates(target_dates: str | list[str]) -> list[str]:
    """設定の値（文字列か一覧）を、対象日の一覧にする。"""
    items = [target_dates] if isinstance(target_dates, str) else list(target_dates)
    dates: list[str] = []
    for item in items:
        text = item.strip()
        if not text:
            continue
        if not _is_target_date(text):
            raise ComkenError(
                f"対象日の書き方が違います: {text}\n"
                "対処: config.ini の [REPORT] の TARGET_DATES は YYYY-MM-DD で書いてください"
                "（例: TARGET_DATES = [2026-11-15, 2025-11-15]）。"
            )
        dates.append(text)
    # 同じ日を 2 回書いても、2 回分は出さない
    return list(dict.fromkeys(dates))


def _is_target_date(text: str) -> bool:
    """YYYY-MM-DD の形で、実行できる日か。"""
    if not DATE_PATTERN.fullmatch(text):
        return False
    try:
        datetime.date.fromisoformat(text)
    except ValueError:
        return False
    return True


def _read_records(connection: sqlite3.Connection) -> list[tuple[str, str]]:
    """取込記録から、年度と日付の組を全部読む。"""
    rows = connection.execute('SELECT "年度", "日付" FROM "取込記録" ORDER BY "日付"').fetchall()
    return [(row[0], row[1]) for row in rows]


def _base_day(records: Sequence[tuple[str, str]], date: str) -> tuple[str, str] | None:
    """対象日以前で一番新しい日（基準日）と、その年度を返す。"""
    candidates = [(day, year) for year, day in records if day <= date]
    if not candidates:
        return None
    return max(candidates)


def _table_sql_paths(table_query_folder: Path) -> list[Path]:
    """tables/ の .sql を、名前の順に返す。"""
    paths = sorted(table_query_folder.glob("*.sql"))
    for sql_path in paths:
        _check_table_name(sql_path.stem)
    return paths


def _check_table_name(name: str) -> None:
    """表の名前を確かめる（本物の表とぶつかると、SQL の対象が別のものになる）。"""
    if name in FORBIDDEN_TABLE_NAMES or name.lower().startswith("sqlite_"):
        raise ComkenError(
            f"tables/ の表の名前「{name}」は使えません"
            "（この名前の表を作ると、本物の表とぶつかります）。\n"
            "対処: tables/ の .sql のファイル名を、別の名前に変えてください。"
        )


def _create_target_table(connection: sqlite3.Connection, target: _Target) -> None:
    """対象日の全件を、一時表「対象日の明細」にする。"""
    connection.execute(f"DROP TABLE IF EXISTS temp.{_quote(TARGET_TABLE)}")
    connection.execute(
        f"CREATE TEMP TABLE {_quote(TARGET_TABLE)} AS "
        "SELECT ? AS 対象日, ? AS 基準日, 明細.* FROM 明細 "
        # 基準日の全件 = 基準日までに出ていて、基準日にはまだ無くなっていない行
        # （列の別名「基準日」は使わない。Excel に同じ名前の列があると、そちらを見てしまう）
        "WHERE 年度 = ? AND 初日 <= ? AND (終了日 = '' OR ? < 終了日)",
        (target.date, target.base_date, target.year, target.base_date, target.base_date),
    )


def _create_table_queries(connection: sqlite3.Connection, table_paths: Sequence[Path]) -> None:
    """tables/ の .sql で一時表を作り直す（対象日が変わるたびに作り直す）。"""
    for sql_path in table_paths:
        connection.execute(f"DROP TABLE IF EXISTS temp.{_quote(sql_path.stem)}")
    for sql_path in table_paths:
        sql = sql_path.read_text(encoding="utf-8")
        try:
            connection.execute(f"CREATE TEMP TABLE {_quote(sql_path.stem)} AS {sql}")
        except sqlite3.Error as error:
            raise ComkenError(
                f"tables/ の SQL が動きませんでした: {sql_path.name}\n"
                f"sqlite3 のメッセージ: {error}\n"
                "対処: SQL を直して、もう一度実行してください。"
            ) from error


def _write_sheets(
    workbook: Workbook,
    connection: sqlite3.Connection,
    sql_paths: Sequence[Path],
    table_paths: Sequence[Path],
    targets: Sequence[_Target],
) -> None:
    """対象日ごとに一時表を作り、queries/ の .sql を実行してシートに書く。"""
    table_names = [sql_path.stem for sql_path in table_paths]
    sheets: dict[str, WriteOnlyWorksheet] = {}
    row_counts: dict[str, int] = {}
    for target in targets:
        _create_target_table(connection, target)
        _create_table_queries(connection, table_paths)
        for sql_path in sql_paths:
            sql = sql_path.read_text(encoding="utf-8")
            if _uses_target_date(sql, table_names):
                _append_target_sheet(
                    workbook, connection, sql_path, sql, target, sheets, row_counts
                )
            elif sql_path.stem not in sheets:
                _add_sheet(workbook, connection, sql_path, sql, sheets, row_counts)


def _uses_target_date(sql: str, table_names: Sequence[str]) -> bool:
    """SQL が対象日ごとの表を使うかどうか。

    コメントと '…' の文字は見ない。表の名前は、前後が名前の続き（文字・数字・_）でないときだけ
    当てる（「判定」の表があっても、列の「判定結果」では当てない）。
    """
    code = re.sub(r"--[^\n]*|/\*.*?\*/|'(?:[^']|'')*'", " ", sql, flags=re.DOTALL).lower()
    return any(
        re.search(rf"(?<!\w){re.escape(name.lower())}(?!\w)", code)
        for name in (TARGET_TABLE, *table_names)
    )


def _append_target_sheet(
    workbook: Workbook,
    connection: sqlite3.Connection,
    sql_path: Path,
    sql: str,
    target: _Target,
    sheets: dict[str, WriteOnlyWorksheet],
    row_counts: dict[str, int],
) -> None:
    """対象日ごとの SQL を実行して、1 シートに縦に積む（見出しは 1 回だけ）。"""
    cursor = _execute(connection, sql, sql_path)
    name = sql_path.stem
    columns = [column[0] for column in cursor.description]
    # SQL が「対象日」「基準日」を選んでいれば、それを使う（二重に出さない）。
    # 選んでいなければ、どの対象日の行か分かるよう先頭に足す
    added = {"対象日": target.date, "基準日": target.base_date}
    added = {column: value for column, value in added.items() if column not in columns}
    if name not in sheets:
        sheet = _create_sheet(workbook, sql_path)
        sheet.append([*added, *columns])
        sheets[name] = sheet
        row_counts[name] = 1
    sheet = sheets[name]
    for row in cursor:
        _check_row_limit(name, row_counts)
        sheet.append([*added.values(), *row])
        row_counts[name] += 1


def _add_sheet(
    workbook: Workbook,
    connection: sqlite3.Connection,
    sql_path: Path,
    sql: str,
    sheets: dict[str, WriteOnlyWorksheet],
    row_counts: dict[str, int],
) -> None:
    """1 回だけ実行する SQL を、1 シートに書く。"""
    cursor = _execute(connection, sql, sql_path)
    sheet = _create_sheet(workbook, sql_path)
    sheet.append([column[0] for column in cursor.description])
    sheets[sql_path.stem] = sheet
    row_counts[sql_path.stem] = 1
    for row in cursor:
        _check_row_limit(sql_path.stem, row_counts)
        sheet.append(row)
        row_counts[sql_path.stem] += 1


def _execute(connection: sqlite3.Connection, sql: str, sql_path: Path) -> sqlite3.Cursor:
    """SQL を実行する。動かなかったら、どの .sql なのかを出して止まる。"""
    try:
        cursor = connection.execute(sql)
    except sqlite3.Error as error:
        raise ComkenError(
            f"集計の SQL が動きませんでした: {sql_path.name}\n"
            f"sqlite3 のメッセージ: {error}\n"
            "対処: SQL を直して、もう一度実行してください。"
        ) from error
    if cursor.description is None:
        raise ComkenError(
            f"集計の SQL が結果を返しませんでした: {sql_path.name}\n対処: SELECT を書いてください。"
        )
    return cursor


def _check_row_limit(name: str, row_counts: dict[str, int]) -> None:
    """1 シートに入る行数を越えたら止まる。"""
    if row_counts.get(name, 0) + 1 > EXCEL_MAX_ROWS:
        raise ComkenError(
            f"集計の結果が、見出しを含めて 1 シートの上限 {EXCEL_MAX_ROWS} 行を超えました: {name}\n"
            "対処: 集計の粒度を粗くしてください（GROUP BY を足すなど）。"
        )


def _close_sheets(workbook: Workbook) -> None:
    """書き込み途中のシートを閉じる（一時ファイルを残さない）。"""
    for worksheet in workbook.worksheets:
        if isinstance(worksheet, WriteOnlyWorksheet) and not worksheet.closed:
            worksheet.close()


def _create_sheet(workbook: Workbook, sql_path: Path) -> WriteOnlyWorksheet:
    """シートを作る。Excel のシート名に使えない文字があればエラーにする。"""
    title = sql_path.stem
    try:
        return workbook.create_sheet(title=title)
    except ValueError as error:
        raise ComkenError(
            f"シート名に使えない文字があります: {title}\n"
            "対処: .sql のファイル名を、Excel のシート名に使える文字に直してください。"
        ) from error


def _quote(name: str) -> str:
    """SQL の識別子として使える形にする（中の " は "" に 2 倍にする）。"""
    return '"' + name.replace('"', '""') + '"'
