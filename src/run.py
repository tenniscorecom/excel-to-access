"""src/run.py — 年度の Excel → CSV → SQLite（明細）→ 集計（Excel）の流れ。

Excel の読み取りと CSV 作りは全部の年度をまとめて並行で動かす。
SQLite は 1 つのファイルに書くので、年度を 1 つずつ順に処理する。
"""

import logging
from pathlib import Path

from comken import config
from comken.exceptions import ComkenError
from comken.runtime import is_dry_run

from src.constants import (
    HEADER_ROW,
    LAST_COLUMN_NAMES,
    RENAME_COLUMNS,
    SHEET_NAME,
    YEAR_FOLDER_SUFFIX,
)
from src.convert import convert_excels
from src.load import load_years
from src.report import write_reports

logger = logging.getLogger(__name__)

EXCEL_SUFFIXES = (".xlsx", ".xlsm")
# Excel で開いている間だけできる「~$」のファイル
LOCK_FILE_PREFIX = "~$"


def run() -> None:
    """INPUT_FOLDER の Excel を表「明細」に年度ごとの行として入れ、集計を Excel に出す。"""
    # ── 1. 年度ごとに Excel を集める ──
    excels = {
        folder: _find_excels(folder) for folder in _find_year_folders(config.FILES.INPUT_FOLDER)
    }
    for folder, paths in excels.items():
        logger.info("%s の Excel: %d 件", folder.name, len(paths))
    if is_dry_run():
        logger.info("dry-run のため、CSV と SQLite には何も書きません")
        return

    # 出力先・SQLite・集計の場所は config.ini で決める（PC ごとに違うため）
    output_folder = config.FILES.OUTPUT_FOLDER
    database_path = config.FILES.DATABASE_PATH
    query_folder = config.FILES.QUERY_FOLDER
    result_path = config.FILES.RESULT_PATH

    # ── 2. Excel 1 つにつき CSV を 1 つ作る（全部の年度をまとめて）──
    # targets: 読む Excel と、書く CSV の組。years: 年度の名前 → その年度の CSV
    targets: list[tuple[Path, Path]] = []
    years: dict[str, dict[str, Path]] = {}
    for input_folder, excel_paths in excels.items():
        year_folder = output_folder / input_folder.name
        # 読むシートや見出し行を変えたとき、前の設定で作った CSV を使い回さないようフォルダを分ける
        parts_folder = year_folder / "Excelごと" / f"{SHEET_NAME}_{HEADER_ROW}行目"
        for path in excel_paths:
            # 年度のフォルダから見た Excel の相対パス（表の「元のExcel」列に入れる）
            relative_path = path.relative_to(input_folder)
            csv_path = parts_folder / relative_path.with_suffix(f"{path.suffix}.csv")
            years.setdefault(input_folder.name, {})[relative_path.as_posix()] = csv_path
            targets.append((path, csv_path))
    convert_excels(targets, SHEET_NAME, HEADER_ROW, LAST_COLUMN_NAMES)

    # ── 3. 表「明細」に年度ごとの行を入れる ──
    load_years(years, RENAME_COLUMNS, database_path)

    # ── 4. QUERY_FOLDER の SQL を実行して、集計の Excel に書く ──
    write_reports(query_folder, result_path, database_path)

    size_mb = database_path.stat().st_size // (1024 * 1024)
    logger.info("SQLite のファイルは %d MB です", size_mb)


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
