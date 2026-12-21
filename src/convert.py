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

from src.constants import WORKER_COUNT
from src.sheet import read_sheet

logger = logging.getLogger(__name__)

# 経過をログに出す間隔（ファイル数）
PROGRESS_INTERVAL = 20
CSV_ENCODING = "utf-8-sig"


def convert_excels(
    targets: Sequence[tuple[Path, Path]],
    sheet_name: str,
    header_row: int,
    last_names: Sequence[str],
) -> None:
    """（Excel, 出力する CSV）の組を変換する。読めない Excel があれば、残りを済ませてから止まる。"""
    # 前に移したあと変わっていない Excel を除く
    unconverted = set(find_unconverted(targets, last_names))
    waiting = [(excel, csv) for excel, csv in targets if excel in unconverted]
    logger.info(
        "CSV へ移す Excel: %d 件（変更が無い %d 件は飛ばす）",
        len(waiting),
        len(targets) - len(waiting),
    )

    errors: list[str] = []
    # WORKER_COUNT 本の Python を同時に動かし、手の空いたものから次の Excel を渡す
    with ProcessPoolExecutor(max_workers=WORKER_COUNT) as executor:
        jobs = {
            executor.submit(_convert, excel, csv, sheet_name, header_row, last_names): excel
            for excel, csv in waiting
        }
        # 終わったものから順に受け取り、失敗していないかを見る
        for done_count, job in enumerate(as_completed(jobs), start=1):
            # 一晩かけた処理が 1 ファイルのために止まらないよう、失敗は最後にまとめて伝える
            error = job.exception()
            if isinstance(error, (ComkenError, OSError)):
                errors.append(f"{jobs[job]}: {error}")
            elif error is not None:
                # Excel のせいではない、思いがけないエラーはすぐに止める
                raise error
            if done_count % PROGRESS_INTERVAL == 0:
                logger.info("%d / %d 件", done_count, len(waiting))

    if errors:
        raise ComkenError(
            f"読めない Excel が {len(errors)} 件あるため、年度の CSV は作りませんでした。\n"
            + "\n".join(errors)
            + "\n対処: 上の Excel を直して、もう一度実行してください（済んだ分は飛ばします）。"
        )


def find_unconverted(
    targets: Sequence[tuple[Path, Path]],
    last_names: Sequence[str],
) -> list[Path]:
    """まだ CSV になっていない Excel を返す。

    CSV が無い、最後の列の見出しが違う、Excel より古い（更新日時が違う）のときが対象。
    「CSV が揃っているか」の判断はここにまとめる（csv 工程と load 工程で使い分けるため）。
    """
    return [excel for excel, csv in targets if not _is_converted(excel, csv, last_names[0])]


def read_header(csv_path: Path) -> list[str]:
    """CSV の見出しの行を返す。"""
    with csv_path.open(encoding=CSV_ENCODING, newline="") as file:
        return next(csv.reader(file))


def _is_converted(excel_path: Path, csv_path: Path, last_name: str) -> bool:
    if not csv_path.exists():
        return False
    # 別の列で切った CSV は使わない（最後の列の見出しは、_convert で last_name にそろえてある）
    if read_header(csv_path)[-1] != last_name:
        return False
    # _convert の最後に、CSV の更新日時を Excel とそろえてある。同じなら変わっていない
    return int(csv_path.stat().st_mtime) == int(excel_path.stat().st_mtime)


def _convert(
    excel_path: Path,
    csv_path: Path,
    sheet_name: str,
    header_row: int,
    last_names: Sequence[str],
) -> None:
    # 読んでいる間に Excel が差し替わっても気づけるよう、読む前の更新日時を控える
    modified_at = excel_path.stat().st_mtime
    # 見出しの付け替えは merge.py でする（付け替えを直しても Excel を読み直さずに済む）
    rows = read_sheet(excel_path, sheet_name, header_row, last_names)
    if not rows:
        raise ComkenError(f"シート「{sheet_name}」の {header_row} 行目より下が空です。")

    # 見出しのセル内改行は、Access の列名に使えない
    header = ["" if name is None else "".join(str(name).splitlines()) for name in rows[0]]
    # 最後の列は Excel によって言い方が違うことがあるので、1 つ目の名前にそろえる
    header[-1] = last_names[0]
    # どの行も同じ列数になるよう、一番長い行に合わせて空欄を足す
    width = max(map(len, rows))
    csv_path.parent.mkdir(parents=True, exist_ok=True)
    # 書き終わるまでは別の名前で書く（途中で止まっても、欠けた CSV が残らない）
    with (
        atomic_write(csv_path) as temp_path,
        temp_path.open("w", encoding=CSV_ENCODING, newline="") as file,
    ):
        writer = csv.writer(file)
        for row in [header, *rows[1:]]:
            writer.writerow([*row, *[""] * (width - len(row))])
    # 次に動かしたとき「この Excel は変わっていない」と分かるよう、更新日時をそろえる
    os.utime(csv_path, (modified_at, modified_at))
