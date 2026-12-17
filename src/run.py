"""src/run.py — 年度の Excel → CSV → Access（結果だけ）の流れ。

年度が何個あっても、Excel の読み取りと四半期の CSV 作りは全部まとめて並行で動かす。
Access は 1 つのファイルに書くので、年度を 1 つずつ順に処理する。
"""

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
# INPUT_FOLDER の中で、名前がこれで終わるフォルダを 1 年度分とみなす
YEAR_FOLDER_SUFFIX = "年度"
# access/YearImport.bas の入口
ACCESS_FUNCTION = "ImportYear"


def run() -> None:
    """INPUT_FOLDER の Excel を年度・四半期ごとの CSV にまとめ、Access で処理する。"""
    sheet_name = str(config.EXCEL.SHEET_NAME)
    header_row = config.EXCEL.HEADER_ROW

    excels = {
        folder: _find_excels(folder) for folder in _find_year_folders(config.FILES.INPUT_FOLDER)
    }
    for folder, paths in excels.items():
        logger.info("%s の Excel: %d 件", folder.name, len(paths))
    if is_dry_run():
        logger.info("dry-run のため、CSV と Access には何も書きません")
        return

    targets: list[tuple[Path, Path]] = []
    years: dict[Path, list[Path]] = {}
    for input_folder, excel_paths in excels.items():
        year_folder = config.FILES.OUTPUT_FOLDER / input_folder.name
        # 読むシートや見出し行を変えたとき、前の設定で作った CSV を使い回さないようフォルダを分ける
        parts_folder = year_folder / "Excelごと" / f"{sheet_name}_{header_row}行目"
        years[year_folder] = [
            parts_folder / path.relative_to(input_folder).with_suffix(f"{path.suffix}.csv")
            for path in excel_paths
        ]
        targets += zip(excel_paths, years[year_folder], strict=True)
    convert_excels(targets, sheet_name, header_row)
    row_counts = merge_csvs(years, str(config.EXCEL.LAST_COLUMN), config.EXCEL.RENAME_COLUMNS)

    if not config.FILES.ACCESS_PATH:
        logger.info("ACCESS_PATH が空なので、CSV を作るところまでで終わります")
        return
    _import_to_access(row_counts)


def _find_year_folders(folder: Path) -> list[Path]:
    """中に「〇〇年度」のフォルダがあればそれぞれを、無ければ ``folder`` 自身を 1 年度とする。"""
    year_folders = sorted(path for path in folder.glob(f"*{YEAR_FOLDER_SUFFIX}") if path.is_dir())
    if not year_folders:
        return [folder]
    outside = [
        str(path)
        for path in _list_excels(folder)
        if not any(path.is_relative_to(year_folder) for year_folder in year_folders)
    ]
    if outside:
        # 黙って飛ばすと、件数が足りないことに気づけない
        raise ComkenError(
            f"年度のフォルダの外に Excel が {len(outside)} 件あります。\n"
            + "\n".join(outside)
            + f"\n対処: 「2022年度」のように名前が「{YEAR_FOLDER_SUFFIX}」で終わるフォルダへ"
            "移すか、INPUT_FOLDER の外へ出してください。"
        )
    return year_folders


def _find_excels(folder: Path) -> list[Path]:
    paths = _list_excels(folder)
    if not paths:
        raise ComkenError(
            f"Excel がありません: {folder}\n"
            "対処: config.ini の INPUT_FOLDER に、年度の Excel が入ったフォルダを書いてください。"
        )
    return paths


def _list_excels(folder: Path) -> list[Path]:
    return sorted(
        path
        for path in folder.rglob("*")
        if path.suffix.lower() in EXCEL_SUFFIXES and not path.name.startswith(LOCK_FILE_PREFIX)
    )


def _import_to_access(row_counts: dict[Path, int]) -> None:
    with AccessDatabase(config.FILES.ACCESS_PATH, local_copy=False) as database:
        for year_folder, row_count in row_counts.items():
            year = year_folder.name
            result = str(database.run_function(ACCESS_FUNCTION, year, str(year_folder)))
            # 成功なら読んだ行数、失敗ならエラーの文が返る（VBA でエラーのまま止めると、
            # 見えない Access がダイアログを出して、Python が待ち続けるため）
            if not result.isdigit():
                raise ComkenError(f"Access での処理に失敗しました: {year}: {result}")
            if int(result) != row_count:
                raise ComkenError(
                    f"Access が読んだ行数 {result} が、CSV の行数 {row_count} と違います。"
                    f"Access の「{year}」の結果は正しくないので、使わないでください。"
                )
            logger.info("Access で処理しました: %s %d 行", year, row_count)
    size_mb = config.FILES.ACCESS_PATH.stat().st_size // (1024 * 1024)
    logger.info("Access のファイルは %d MB です", size_mb)
