"""src/run.py — 年度の Excel → CSV → Access（結果だけ）の流れ。"""

import logging
from pathlib import Path

from comken import config
from comken.exceptions import ComkenError
from comken.runtime import is_dry_run
from comken.toolbox.access import AccessDatabase

from src.convert import convert_excels
from src.merge import merge_csvs

logger = logging.getLogger(__name__)

EXCEL_SUFFIXES = (".xlsx", ".xlsm")
# Excel で開いている間だけできる「~$」のファイル
LOCK_FILE_PREFIX = "~$"
# access/YearImport.bas の入口
ACCESS_FUNCTION = "ImportYear"


def run() -> None:
    """INPUT_FOLDER（年度のフォルダ）の Excel を四半期ごとの CSV にまとめ、Access で処理する。"""
    input_folder = config.FILES.INPUT_FOLDER
    sheet_name = str(config.EXCEL.SHEET_NAME)
    header_row = config.EXCEL.HEADER_ROW
    date_column = str(config.EXCEL.DATE_COLUMN)

    excel_paths = _find_excels(input_folder)
    logger.info("%s の Excel: %d 件", input_folder.name, len(excel_paths))
    if is_dry_run():
        logger.info("dry-run のため、CSV と Access には何も書きません")
        return

    year_folder = config.FILES.OUTPUT_FOLDER / input_folder.name
    # 読むシートや見出し行を変えたとき、前の設定で作った CSV を使い回さないようフォルダを分ける
    parts_folder = year_folder / "Excelごと" / f"{sheet_name}_{header_row}行目"
    targets = [
        (path, parts_folder / path.relative_to(input_folder).with_suffix(f"{path.suffix}.csv"))
        for path in excel_paths
    ]
    convert_excels(targets, sheet_name, header_row)
    row_count = merge_csvs(
        [csv_path for _, csv_path in targets],
        year_folder,
        date_column,
        str(config.EXCEL.LAST_COLUMN),
        config.EXCEL.RENAME_COLUMNS,
    )

    if not config.FILES.ACCESS_PATH:
        logger.info("ACCESS_PATH が空なので、CSV を作るところまでで終わります")
        return
    _import_to_access(year_folder, row_count)


def _find_excels(folder: Path) -> list[Path]:
    paths = sorted(
        path
        for path in folder.rglob("*")
        if path.suffix.lower() in EXCEL_SUFFIXES and not path.name.startswith(LOCK_FILE_PREFIX)
    )
    if not paths:
        raise ComkenError(
            f"Excel がありません: {folder}\n"
            "対処: config.ini の INPUT_FOLDER に、年度の Excel が入ったフォルダを書いてください。"
        )
    return paths


def _import_to_access(year_folder: Path, row_count: int) -> None:
    with AccessDatabase(config.FILES.ACCESS_PATH, local_copy=False) as database:
        result = str(database.run_function(ACCESS_FUNCTION, year_folder.name, str(year_folder)))
    # 成功なら読んだ行数、失敗ならエラーの文が返る（VBA でエラーのまま止めると、
    # 見えない Access がダイアログを出して、Python が待ち続けるため）
    if not result.isdigit():
        raise ComkenError(f"Access での処理に失敗しました: {result}")
    if int(result) != row_count:
        raise ComkenError(
            f"Access が読んだ行数 {result} が、CSV の行数 {row_count} と違います。"
            f"Access の「{year_folder.name}」の結果は正しくないので、使わないでください。"
        )
    size_mb = config.FILES.ACCESS_PATH.stat().st_size // (1024 * 1024)
    logger.info("Access で処理しました: %d 行（Access のファイルは %d MB）", row_count, size_mb)
