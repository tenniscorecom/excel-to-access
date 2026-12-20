"""src/report.py — queries/ の .sql を実行し、集計.xlsx に書く。

会社の PC では SQLite を見る道具を入れられないので、集計の結果は Excel に出す。
.sql は queries/ に置く（Python には書かない）。1 つの .sql が 1 シートになる。
"""

import logging
import sqlite3
from contextlib import closing
from pathlib import Path

from comken.core.files import atomic_write
from comken.exceptions import ComkenError
from openpyxl import Workbook
from openpyxl.worksheet._write_only import WriteOnlyWorksheet

logger = logging.getLogger(__name__)

# Excel の 1 シートに置ける行数（1 行目は列名）
EXCEL_MAX_ROWS = 1_048_576


def write_reports(query_folder: Path, result_path: Path, database_path: Path) -> None:
    """queries/ の .sql を 1 つずつ実行し、集計.xlsx の 1 シートずつに書く。"""
    sql_paths = sorted(query_folder.glob("*.sql"))
    if not sql_paths:
        logger.info("queries に .sql が無いので、集計は作りません")
        return

    result_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook(write_only=True)
    try:
        with closing(sqlite3.connect(database_path)) as connection:
            for sql_path in sql_paths:
                _add_sheet(workbook, connection, sql_path)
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
    logger.info("集計を %d シート書きました: %s", len(sql_paths), result_path.name)


def _close_sheets(workbook: Workbook) -> None:
    """書き込み途中のシートを閉じる（一時ファイルを残さない）。"""
    for worksheet in workbook.worksheets:
        if isinstance(worksheet, WriteOnlyWorksheet) and not worksheet.closed:
            worksheet.close()


def _add_sheet(workbook: Workbook, connection: sqlite3.Connection, sql_path: Path) -> None:
    """1 つの .sql を実行し、結果を 1 シートに書く。"""
    sql = sql_path.read_text(encoding="utf-8")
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
    sheet = _create_sheet(workbook, sql_path)
    sheet.append([description[0] for description in cursor.description])
    for row_count, row in enumerate(cursor, start=1):
        # 1 行目は列名なので、入る行は 1 行ぶん少ない
        if row_count + 1 > EXCEL_MAX_ROWS:
            raise ComkenError(
                f"集計の結果が {EXCEL_MAX_ROWS} 行を超えました: {sql_path.name}\n"
                "対処: 集計の粒度を粗くしてください（GROUP BY を足すなど）。"
            )
        sheet.append(row)


def _create_sheet(workbook: Workbook, sql_path: Path):
    """シートを作る。Excel のシート名に使えない文字があればエラーにする。"""
    title = sql_path.stem
    try:
        return workbook.create_sheet(title=title)
    except ValueError as error:
        raise ComkenError(
            f"シート名に使えない文字があります: {title}\n"
            "対処: .sql のファイル名を、Excel のシート名に使える文字に直してください。"
        ) from error
