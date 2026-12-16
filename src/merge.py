"""src/merge.py — Excel ごとの CSV を年度の CSV にまとめ、Access 用の schema.ini を添える。"""

import csv
import logging
from collections.abc import Iterator, Sequence
from pathlib import Path

from comken.core.files import atomic_write, delete_files
from comken.exceptions import ComkenError

from src.convert import CSV_ENCODING

logger = logging.getLogger(__name__)

# 1 つの CSV の上限。Access のテキスト読み込みは、4GB を超えた分の行をエラーも出さずに捨てる。
# 2GB を超える CSV の報告もまちまちなので、2GB より手前で次のファイルに分ける
MAX_CSV_BYTES = 1_900_000_000
# Access の短いテキストに入る文字数と、1 つの表に置ける列数
ACCESS_TEXT_LENGTH = 255
ACCESS_MAX_COLUMNS = 255


def merge_csvs(csv_paths: Sequence[Path], year_folder: Path) -> int:
    """年度の CSV（``2025年度.csv``。大きければ ``2025年度_2.csv`` …）を作り、行数を返す。"""
    columns = _read_header(csv_paths[0])
    if len(columns) > ACCESS_MAX_COLUMNS:
        raise ComkenError(
            f"列が {len(columns)} 個あります。Access で扱えるのは {ACCESS_MAX_COLUMNS} 列までです。"
        )
    _check_headers(csv_paths, columns)

    # 分かれる数が前回より減ったとき、残った古い CSV まで Access が読まないよう先に消す
    delete_files(year_folder.glob("*.csv"))
    row_count = 0
    long_columns: set[str] = set()
    names: list[str] = []
    for number, group in enumerate(_split_by_size(csv_paths), start=1):
        name = f"{year_folder.name}.csv" if number == 1 else f"{year_folder.name}_{number}.csv"
        names.append(name)
        with (
            atomic_write(year_folder / name) as temp_path,
            temp_path.open("w", encoding=CSV_ENCODING, newline="") as file,
        ):
            writer = csv.writer(file)
            writer.writerow(columns)
            for row in _iter_rows(group, columns):
                writer.writerow(row)
                row_count += 1
                if max(map(len, row)) > ACCESS_TEXT_LENGTH:
                    long_columns.update(_long_columns(columns, row))
    _write_schema(year_folder / "schema.ini", names, columns, long_columns)
    logger.info("年度の CSV: %s（%d 行）", "、".join(names), row_count)
    return row_count


def _read_header(csv_path: Path) -> list[str]:
    with csv_path.open(encoding=CSV_ENCODING, newline="") as file:
        return next(csv.reader(file))


def _check_headers(csv_paths: Sequence[Path], columns: list[str]) -> None:
    different = []
    for path in csv_paths:
        header = _read_header(path)
        if set(header) != set(columns):
            missing = [column for column in columns if column not in header]
            extra = [column for column in header if column not in columns]
            different.append(f"{path.stem}: 無い列={missing} 余分な列={extra}")
    if different:
        raise ComkenError(
            f"見出しが {csv_paths[0].stem} と違う Excel があるため、まとめられません。\n"
            + "\n".join(different)
            + "\n対処: Excel の見出しをそろえるか、年度のフォルダを分けてください。"
        )


def _split_by_size(csv_paths: Sequence[Path]) -> list[list[Path]]:
    groups: list[list[Path]] = [[]]
    total = 0
    for path in csv_paths:
        size = path.stat().st_size
        if groups[-1] and total + size > MAX_CSV_BYTES:
            groups.append([])
            total = 0
        groups[-1].append(path)
        total += size
    return groups


def _iter_rows(csv_paths: Sequence[Path], columns: list[str]) -> Iterator[list[str]]:
    for path in csv_paths:
        with path.open(encoding=CSV_ENCODING, newline="") as file:
            reader = csv.reader(file)
            header = next(reader)
            # 列の並びだけが違う Excel は、並べ替えて受け入れる
            order = [header.index(column) for column in columns]
            for row in reader:
                yield [row[index] for index in order]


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
