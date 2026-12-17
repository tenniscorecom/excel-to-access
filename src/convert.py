"""src/convert.py — Excel の 1 シートを、Excel 1 ファイルにつき 1 つの CSV へ移す。

全体の時間のほとんどはここで使う。CPU の数だけ並行して読み、前に移したあと変わっていない
Excel は飛ばす（途中で止まっても、もう一度動かせば続きから始まる）。
"""

import csv
import logging
import os
from collections.abc import Sequence
from concurrent.futures import ProcessPoolExecutor, as_completed
from pathlib import Path

from comken.core.files import atomic_write
from comken.exceptions import ComkenError

from src.sheet import read_sheet

logger = logging.getLogger(__name__)

# 同時に動かす本数。CPU の数より増やしても速くならない。メモリは 1 本で 200MB ほど使うので、
# 8GB の PC でも動くよう 16 本までにする
WORKER_COUNT = min(os.cpu_count() or 1, 16)
# 経過をログに出す間隔（ファイル数）
PROGRESS_INTERVAL = 20
CSV_ENCODING = "utf-8-sig"


def convert_excels(targets: Sequence[tuple[Path, Path]], sheet_name: str, header_row: int) -> None:
    """（Excel, 出力する CSV）の組を変換する。読めない Excel があれば、残りを済ませてから止まる。"""
    waiting = [(excel, csv) for excel, csv in targets if not _is_converted(excel, csv)]
    logger.info(
        "CSV へ移す Excel: %d 件（変更が無い %d 件は飛ばす）",
        len(waiting),
        len(targets) - len(waiting),
    )

    errors: list[str] = []
    with ProcessPoolExecutor(max_workers=WORKER_COUNT) as executor:
        jobs = {
            executor.submit(_convert, excel, csv, sheet_name, header_row): excel
            for excel, csv in waiting
        }
        for done_count, job in enumerate(as_completed(jobs), start=1):
            # 一晩かけた処理が 1 ファイルのために止まらないよう、失敗は最後にまとめて伝える
            error = job.exception()
            if isinstance(error, (ComkenError, OSError)):
                errors.append(f"{jobs[job]}: {error}")
            elif error is not None:
                raise error
            if done_count % PROGRESS_INTERVAL == 0:
                logger.info("%d / %d 件", done_count, len(waiting))

    if errors:
        raise ComkenError(
            f"読めない Excel が {len(errors)} 件あるため、年度の CSV は作りませんでした。\n"
            + "\n".join(errors)
            + "\n対処: 上の Excel を直して、もう一度実行してください（済んだ分は飛ばします）。"
        )


def _is_converted(excel_path: Path, csv_path: Path) -> bool:
    if not csv_path.exists():
        return False
    return int(csv_path.stat().st_mtime) == int(excel_path.stat().st_mtime)


def _convert(excel_path: Path, csv_path: Path, sheet_name: str, header_row: int) -> None:
    modified_at = excel_path.stat().st_mtime
    # 見出しの付け替えと切り落としは merge.py でする（設定を変えても Excel を読み直さずに済む）
    rows = read_sheet(excel_path, sheet_name, header_row)
    if not rows:
        raise ComkenError(f"シート「{sheet_name}」の {header_row} 行目より下が空です。")

    # 見出しのセル内改行は、Access の列名に使えない
    header = ["" if name is None else "".join(str(name).splitlines()) for name in rows[0]]
    width = max(map(len, rows))
    csv_path.parent.mkdir(parents=True, exist_ok=True)
    with (
        atomic_write(csv_path) as temp_path,
        temp_path.open("w", encoding=CSV_ENCODING, newline="") as file,
    ):
        writer = csv.writer(file)
        for row in [header, *rows[1:]]:
            writer.writerow([*row, *[""] * (width - len(row))])
    # 次に動かしたとき「この Excel は変わっていない」と分かるよう、更新日時をそろえる
    os.utime(csv_path, (modified_at, modified_at))
