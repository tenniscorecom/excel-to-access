"""src/run.py — 年度の Excel → CSV → Access（結果だけ）の流れ。

年度が何個あっても、Excel の読み取りと四半期の CSV 作りは全部まとめて並行で動かす。
Access は 1 つのファイルに書くので、年度を 1 つずつ順に処理する。
"""

import logging
from pathlib import Path

from comken import config
from comken.core.columns import column_number
from comken.exceptions import ComkenError
from comken.runtime import is_dry_run
from comken.toolbox.access import AccessDatabase

from src.constants import (
    ACCESS_PATH,
    HEADER_ROW,
    LAST_COLUMN,
    OUTPUT_FOLDER,
    RENAME_COLUMNS,
    SHEET_NAME,
    YEAR_FOLDER_SUFFIX,
)
from src.convert import convert_excels
from src.merge import merge_csvs

logger = logging.getLogger(__name__)

EXCEL_SUFFIXES = (".xlsx", ".xlsm")
# Excel で開いている間だけできる「~$」のファイル
LOCK_FILE_PREFIX = "~$"
# access/YearImport.bas の入口
ACCESS_FUNCTION = "ImportYear"


def run() -> None:
    """INPUT_FOLDER の Excel を年度・四半期ごとの CSV にまとめ、Access で処理する。"""
    # 「BP」のような列記号を、左から何番目の列かに直す（書き間違いなら、読み始める前に止まる）
    column_count = column_number(LAST_COLUMN)

    # ── 1. 年度ごとに Excel を集める ──
    excels = {
        folder: _find_excels(folder) for folder in _find_year_folders(config.FILES.INPUT_FOLDER)
    }
    for folder, paths in excels.items():
        logger.info("%s の Excel: %d 件", folder.name, len(paths))
    if is_dry_run():
        logger.info("dry-run のため、CSV と Access には何も書きません")
        return

    # ── 2. Excel 1 つにつき CSV を 1 つ作る（全部の年度をまとめて）──
    # targets: 読む Excel と、書く CSV の組。years: 年度の出力先 → その年度の CSV
    targets: list[tuple[Path, Path]] = []
    years: dict[Path, list[Path]] = {}
    for input_folder, excel_paths in excels.items():
        year_folder = OUTPUT_FOLDER / input_folder.name
        # 読む範囲を変えたとき、前の設定で作った CSV を使い回さないようフォルダを分ける
        read_range = f"{SHEET_NAME}_{HEADER_ROW}行目_{LAST_COLUMN}列まで"
        parts_folder = year_folder / "Excelごと" / read_range
        years[year_folder] = [
            parts_folder / path.relative_to(input_folder).with_suffix(f"{path.suffix}.csv")
            for path in excel_paths
        ]
        targets += zip(excel_paths, years[year_folder], strict=True)
    convert_excels(targets, SHEET_NAME, HEADER_ROW, column_count)
    # ── 3. 四半期ごとの CSV にまとめる ──
    row_counts = merge_csvs(years, LAST_COLUMN, RENAME_COLUMNS)

    # ── 4. Access で処理し、結果だけを Access に残す ──
    if ACCESS_PATH is None:
        logger.info("ACCESS_PATH が None なので、CSV を作るところまでで終わります")
        return
    _import_to_access(ACCESS_PATH, row_counts)


def _find_year_folders(folder: Path) -> list[Path]:
    """中に「〇〇年度」のフォルダがあればそれぞれを、無ければ ``folder`` 自身を 1 年度とする。"""
    year_folders = sorted(path for path in folder.glob(f"*{YEAR_FOLDER_SUFFIX}") if path.is_dir())
    # 年度のフォルダが並んでいなければ、INPUT_FOLDER そのものが年度のフォルダ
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


def _import_to_access(access_path: Path, row_counts: dict[Path, int]) -> None:
    with AccessDatabase(access_path, local_copy=False) as database:
        for year_folder, row_count in row_counts.items():
            year = year_folder.name
            result = str(database.run_function(ACCESS_FUNCTION, year, str(year_folder)))
            # 成功なら読んだ行数、失敗ならエラーの文が返る（VBA でエラーのまま止めると、
            # 見えない Access がダイアログを出して、Python が待ち続けるため）
            if not result.isdigit():
                raise ComkenError(f"Access での処理に失敗しました: {year}: {result}")
            # Access が途中までしか読めていないと、行数が合わない
            if int(result) != row_count:
                raise ComkenError(
                    f"Access が読んだ行数 {result} が、CSV の行数 {row_count} と違います。"
                    f"Access の「{year}」の結果は正しくないので、使わないでください。"
                )
            logger.info("Access で処理しました: %s %d 行", year, row_count)
    size_mb = access_path.stat().st_size // (1024 * 1024)
    logger.info("Access のファイルは %d MB です", size_mb)
