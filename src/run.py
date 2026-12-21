"""src/run.py — 年度の Excel → SQLite（明細）→ 集計（Excel）の流れ。

2 つの工程に分けている（`python main.py load` / `report`、引数なしなら両方）。
Excel を読むのは 1 工程目だけなので、集計の SQL を直したときは 2 工程目だけ動かせる。

Excel の読み取りは CPU の数だけ並行で動かす。SQLite は 1 つのファイルに書くので、書き込みは 1 つ。
"""

import logging
from dataclasses import dataclass
from pathlib import Path

from comken import config
from comken.exceptions import ComkenError, ConfigKeyNotFoundError
from comken.runtime import is_dry_run

from src.constants import (
    HEADER_ROW,
    LAST_COLUMN_NAMES,
    RENAME_COLUMNS,
    SHEET_NAME,
    YEAR_FOLDER_SUFFIX,
)
from src.load import ReadSettings, load_years
from src.report import write_reports

logger = logging.getLogger(__name__)

EXCEL_SUFFIXES = (".xlsx", ".xlsm")
# Excel で開いている間だけできる「~$」のファイル
LOCK_FILE_PREFIX = "~$"


@dataclass(frozen=True)
class _Plan:
    """集めた Excel。

    ``years`` は 年度の名前 → {年度から見た Excel の相対パス: Excel のファイル}。
    """

    input_folder: Path
    years: dict[str, dict[str, Path]]


def load_database(plan: _Plan | None = None) -> None:
    """工程 1: Excel を SQLite の表「明細」に入れる。"""
    if plan is None:
        plan = _plan()
    if is_dry_run():
        logger.info("dry-run のため、SQLite には何も書きません")
        return
    database_path = config.FILES.DATABASE_PATH
    settings = ReadSettings(
        sheet_name=SHEET_NAME,
        header_row=HEADER_ROW,
        last_names=tuple(LAST_COLUMN_NAMES),
        rename_columns=dict(RENAME_COLUMNS),
    )
    load_years(plan.years, settings, database_path)
    size_mb = database_path.stat().st_size // (1024 * 1024)
    logger.info("SQLite のファイルは %d MB です", size_mb)


def write_report() -> None:
    """工程 2: 対象日ごとの全件を集計して、集計の Excel に書く。"""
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
    write_reports(
        config.FILES.QUERY_FOLDER,
        config.FILES.TABLE_QUERY_FOLDER,
        config.FILES.RESULT_PATH,
        database_path,
        _target_dates(),
    )


def run() -> None:
    """2 つの工程を順に動かす（Excel → SQLite → 集計）。"""
    # Excel を 2 回探さないよう、計画は 1 回作って load 工程に渡す
    plan = _plan()
    load_database(plan)
    write_report()


# 工程の名前 → 呼ぶ関数。main.py から使う（引数なしなら run() が 2 つを順に回す）
STEPS = {
    "load": load_database,
    "report": write_report,
}


def _target_dates() -> str | list[str]:
    """[REPORT] の TARGET_DATES を読む。"""
    try:
        return config.REPORT.TARGET_DATES
    except ConfigKeyNotFoundError as error:
        # [REPORT] の節は有るが TARGET_DATES のキーが無い
        raise ComkenError(
            "config.ini に [REPORT] の TARGET_DATES がありません。\n"
            "対処: config.ini に次の 1 行を書き足してください。\n"
            "TARGET_DATES = [2026-11-15, 2025-11-15]"
        ) from error
    except ComkenError as error:
        # [REPORT] の節そのものが無い
        raise ComkenError(
            "config.ini に [REPORT] の節がありません。\n"
            "対処: config.ini に次の 2 行を書き足してください。\n"
            "[REPORT]\n"
            "TARGET_DATES = [2026-11-15, 2025-11-15]"
        ) from error


def _plan() -> _Plan:
    """Excel を集めて、年度ごとの一覧を作る。"""
    input_folder = config.FILES.INPUT_FOLDER
    years: dict[str, dict[str, Path]] = {}
    for year_folder in _find_year_folders(input_folder):
        excel_paths = _find_excels(year_folder)
        logger.info("%s の Excel: %d 件", year_folder.name, len(excel_paths))
        files: dict[str, Path] = {}
        for path in excel_paths:
            # 年度のフォルダから見た Excel の相対パス（表の「初出のExcel」列に入る）
            relative_path = path.relative_to(year_folder)
            files[relative_path.as_posix()] = path
        years[year_folder.name] = files
    return _Plan(input_folder=input_folder, years=years)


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
