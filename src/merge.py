"""src/merge.py — Excel ごとの CSV を四半期ごとの CSV にまとめ、schema.ini を添える。"""

import csv
import logging
from collections import Counter
from collections.abc import Iterator, Sequence
from contextlib import ExitStack
from functools import lru_cache
from pathlib import Path

from comken.core.dates import parse_cell_date
from comken.core.files import atomic_write, delete_files
from comken.exceptions import ComkenError

from src.convert import CSV_ENCODING

logger = logging.getLogger(__name__)

# CSV 1 つに入れる月数。Access のテキスト読み込みは、4GB を超えた分の行をエラーも出さずに捨てる。
# 四半期でも大きすぎるときは 1（月ごと）にする
MONTHS_PER_CSV = 3
# 日付が空・日付として読めない行の行き先。捨てると件数が合わなくなるので残す
NO_DATE_NAME = "日付なし"
# Access の短いテキストに入る文字数と、1 つの表に置ける列数
ACCESS_TEXT_LENGTH = 255
ACCESS_MAX_COLUMNS = 255


def merge_csvs(csv_paths: Sequence[Path], year_folder: Path, date_column: str) -> int:
    """四半期の CSV（``2025年04-06月.csv`` など）を作り、全部の行数を返す。"""
    columns = _collect_columns(csv_paths)
    if len(columns) > ACCESS_MAX_COLUMNS:
        raise ComkenError(
            f"列が {len(columns)} 個あります。Access で扱えるのは {ACCESS_MAX_COLUMNS} 列までです。"
        )
    if date_column not in columns:
        raise ComkenError(
            f"日付の列「{date_column}」がありません。ある列: {columns}\n"
            "対処: config.ini の DATE_COLUMN を、Excel の見出しと同じ文字にしてください。"
        )

    # 前回だけあった期間の古い CSV まで Access が読まないよう、先に消す
    delete_files(year_folder.glob("*.csv"))
    date_index = columns.index(date_column)
    writers = {}
    row_counts: Counter[str] = Counter()
    long_columns: set[str] = set()
    with ExitStack() as stack:
        for row in _iter_rows(csv_paths, columns):
            # 時刻を落として渡すと、同じ日の行は覚えた結果で済む（何百万行あるので効く）
            period = _period_name(row[date_index].split(" ")[0])
            if period not in writers:
                temp_path = stack.enter_context(atomic_write(year_folder / f"{period}.csv"))
                file = stack.enter_context(temp_path.open("w", encoding=CSV_ENCODING, newline=""))
                writers[period] = csv.writer(file)
                writers[period].writerow(columns)
            writers[period].writerow(row)
            row_counts[period] += 1
            if max(map(len, row)) > ACCESS_TEXT_LENGTH:
                long_columns.update(_long_columns(columns, row))

    names = [f"{period}.csv" for period in row_counts]
    _write_schema(year_folder / "schema.ini", names, columns, long_columns)
    for period, row_count in sorted(row_counts.items()):
        size_mb = (year_folder / f"{period}.csv").stat().st_size // (1024 * 1024)
        logger.info("%s.csv: %d 行（%d MB）", period, row_count, size_mb)
    if row_counts[NO_DATE_NAME]:
        logger.warning(
            "「%s」が日付として読めない行が %d 行あり、%s.csv に入れました",
            date_column,
            row_counts[NO_DATE_NAME],
            NO_DATE_NAME,
        )
    return row_counts.total()


# 何百万行でも日付の種類は年度で 366 ほどなので、一度読んだ日付は覚えておく
@lru_cache(maxsize=10_000)
def _period_name(date_text: str) -> str:
    date = parse_cell_date(date_text)
    if date is None:
        return NO_DATE_NAME
    first_month = date.month - (date.month - 1) % MONTHS_PER_CSV
    last_month = first_month + MONTHS_PER_CSV - 1
    if first_month == last_month:
        return f"{date.year}年{first_month:02}月"
    return f"{date.year}年{first_month:02}-{last_month:02}月"


def _read_header(csv_path: Path) -> list[str]:
    with csv_path.open(encoding=CSV_ENCODING, newline="") as file:
        return next(csv.reader(file))


def _collect_columns(csv_paths: Sequence[Path]) -> list[str]:
    """全部の Excel の見出しを集める。途中から出てきた列は右端に足す。"""
    excel_names: dict[str, list[str]] = {}
    for path in csv_paths:
        for column in _read_header(path):
            excel_names.setdefault(column, []).append(path.stem)
    # 見出しの名前が変わると 2 つの列に分かれるので、一部の Excel にしか無い列を知らせる
    for column, names in excel_names.items():
        if len(names) < len(csv_paths):
            logger.warning(
                "列「%s」があるのは %d 件中 %d 件の Excel だけです（%s から %s まで）。"
                "無い Excel の行は空欄にしました",
                column,
                len(csv_paths),
                len(names),
                names[0],
                names[-1],
            )
    return list(excel_names)


def _iter_rows(csv_paths: Sequence[Path], columns: list[str]) -> Iterator[list[str]]:
    for path in csv_paths:
        with path.open(encoding=CSV_ENCODING, newline="") as file:
            reader = csv.reader(file)
            header = next(reader)
            # 列の並びや数が違う Excel もあるので、見出しの名前で合わせる
            order = [header.index(column) if column in header else None for column in columns]
            for row in reader:
                yield ["" if index is None else row[index] for index in order]


def _long_columns(columns: list[str], row: list[str]) -> list[str]:
    return [
        column
        for column, value in zip(columns, row, strict=True)
        if len(value) > ACCESS_TEXT_LENGTH
    ]


def _write_schema(path: Path, names: list[str], columns: list[str], long_columns: set[str]) -> None:
    """Access に列の型を伝える schema.ini を書く。

    これが無いと Access は先頭の行だけを見て型を決め、数値に見えた列の「A03」や「1,500」を
    エラーも出さずに空欄にする。全部の列を文字として渡し、数値・日付への変換はクエリでする。
    """
    lines: list[str] = []
    for name in names:
        lines += [f"[{name}]", "ColNameHeader=True", "Format=CSVDelimited", "CharacterSet=65001"]
        for number, column in enumerate(columns, start=1):
            column_type = "Memo" if column in long_columns else f"Text Width {ACCESS_TEXT_LENGTH}"
            lines.append(f'Col{number}="{column}" {column_type}')
    # schema.ini は Windows の文字コードで読まれる（CSV 本体の UTF-8 とは別）
    path.write_text("\n".join(lines) + "\n", encoding="cp932")
