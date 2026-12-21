"""src/run.py — 年度の Excel → CSV → SQLite（明細）→ 集計（Excel）の流れ。

3 つの工程に分けている（`python main.py csv` / `load` / `report`、引数なしなら全部）。
Excel を読むのは 1 工程目だけなので、集計の SQL を直したときは 3 つ目だけ動かせる。

Excel の読み取りと CSV 作りは全部の年度をまとめて並行で動かす。
SQLite は 1 つのファイルに書くので、年度を 1 つずつ順に処理する。
"""

import logging
from dataclasses import dataclass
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
from src.convert import convert_excels, find_unconverted
from src.load import load_years
from src.report import write_reports

logger = logging.getLogger(__name__)

EXCEL_SUFFIXES = (".xlsx", ".xlsm")
# Excel で開いている間だけできる「~$」のファイル
LOCK_FILE_PREFIX = "~$"
# 止まったときに Excel の名前を何件まで見せるか
PREVIEW_COUNT = 5


@dataclass(frozen=True)
class _Plan:
    """集めた Excel と、書く CSV の対応。

    ``targets`` は（読む Excel, 書く CSV）の組。
    ``years`` は 年度の名前 → {年度から見た Excel の相対パス: その Excel の CSV}。
    """

    input_folder: Path
    targets: list[tuple[Path, Path]]
    years: dict[str, dict[str, Path]]


def make_csvs(plan: _Plan | None = None) -> None:
    """工程 1: Excel を集めて、Excel ごとの CSV を作る。"""
    if plan is None:
        plan = _plan()
    if is_dry_run():
        logger.info("dry-run のため、CSV には何も書きません")
        return
    convert_excels(plan.targets, SHEET_NAME, HEADER_ROW, LAST_COLUMN_NAMES)


def load_database(plan: _Plan | None = None) -> None:
    """工程 2: Excel ごとの CSV を SQLite の表「明細」に入れる。"""
    if plan is None:
        plan = _plan()
    if is_dry_run():
        logger.info("dry-run のため、SQLite には何も書きません")
        return
    # CSV が揃っていないまま入れると、件数が違う明細になって気づけない
    _check_csvs_ready(plan)
    database_path = config.FILES.DATABASE_PATH
    load_years(plan.years, RENAME_COLUMNS, database_path)
    size_mb = database_path.stat().st_size // (1024 * 1024)
    logger.info("SQLite のファイルは %d MB です", size_mb)


def write_report() -> None:
    """工程 3: 集計の SQL を実行して、集計の Excel に書く。"""
    if is_dry_run():
        logger.info("dry-run のため、集計の Excel には何も書きません")
        return
    database_path = config.FILES.DATABASE_PATH
    if not database_path.exists():
        raise ComkenError(
            f"SQLite がありません: {database_path}\n"
            "対処: 先に `python main.py load` を動かしてください。"
        )
    # 集計だけなら Excel は要らない（Excel が無い PC でも動かせる）
    write_reports(config.FILES.QUERY_FOLDER, config.FILES.RESULT_PATH, database_path)


def run() -> None:
    """3 つの工程を順に動かす（CSV にする → SQLite に入れる → 集計する）。"""
    # Excel を 2 回探さないよう、計画は 1 回作って 1 工程目と 2 工程目に渡す
    plan = _plan()
    make_csvs(plan)
    load_database(plan)
    write_report()


# 工程の名前 → 呼ぶ関数。main.py から使う（引数なしなら run() が 3 つを順に回す）
STEPS = {
    "csv": make_csvs,
    "load": load_database,
    "report": write_report,
}


def _plan() -> _Plan:
    """Excel を集めて、読む Excel と書く CSV の組、年度ごとの CSV の一覧を作る。"""
    input_folder = config.FILES.INPUT_FOLDER
    output_folder = config.FILES.OUTPUT_FOLDER
    excels = {folder: _find_excels(folder) for folder in _find_year_folders(input_folder)}
    for folder, paths in excels.items():
        logger.info("%s の Excel: %d 件", folder.name, len(paths))

    # targets: 読む Excel と、書く CSV の組。years: 年度の名前 → その年度の CSV
    targets: list[tuple[Path, Path]] = []
    years: dict[str, dict[str, Path]] = {}
    for year_folder, excel_paths in excels.items():
        # 読むシートや見出し行を変えたとき、前の設定で作った CSV を使い回さないようフォルダを分ける
        parts_folder = (
            output_folder / year_folder.name / "Excelごと" / f"{SHEET_NAME}_{HEADER_ROW}行目"
        )
        for path in excel_paths:
            # 年度のフォルダから見た Excel の相対パス（表の「元のExcel」列に入れる）
            relative_path = path.relative_to(year_folder)
            csv_path = parts_folder / relative_path.with_suffix(f"{path.suffix}.csv")
            years.setdefault(year_folder.name, {})[relative_path.as_posix()] = csv_path
            targets.append((path, csv_path))
    return _Plan(input_folder=input_folder, targets=targets, years=years)


def _check_csvs_ready(plan: _Plan) -> None:
    """CSV が揃っているか確かめる。揃っていなければ Excel の名前を出して止まる。"""
    unconverted = find_unconverted(plan.targets, LAST_COLUMN_NAMES)
    if not unconverted:
        return
    # Excel は全部 INPUT_FOLDER の中にあるので、フォルダ名からの相対パスで示す
    names = [path.relative_to(plan.input_folder).as_posix() for path in unconverted]
    listed = "\n".join(f"  {name}" for name in names[:PREVIEW_COUNT])
    if len(names) > PREVIEW_COUNT:
        listed += f"\n  （ほか {len(names) - PREVIEW_COUNT} 件）"
    raise ComkenError(
        f"CSV が無い、または古い Excel が {len(names)} 件あります。\n"
        f"{listed}\n"
        "対処: 先に `python main.py csv`（または CSVにする.bat）を動かしてください。"
    )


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
