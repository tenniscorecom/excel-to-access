"""src/merge.py — Excel ごとの CSV を四半期ごとの CSV にまとめ、schema.ini を添える。"""

import csv
import logging
from collections import Counter
from collections.abc import Iterator, Sequence
from contextlib import ExitStack
from functools import lru_cache
from pathlib import Path

from comken.core.columns import column_number
from comken.core.dates import parse_cell_date
from comken.core.files import atomic_write, delete_files
from comken.exceptions import ComkenError
from openpyxl.utils import get_column_letter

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


def merge_csvs(
    csv_paths: Sequence[Path],
    year_folder: Path,
    date_column: str,
    last_column: str,
    rename_texts: Sequence[str],
) -> int:
    """四半期の CSV（``2025年04-06月.csv`` など）を作り、全部の行数を返す。

    ``last_column`` より右の列は捨てる。``rename_texts`` は ``BK: 備考 → 備考（完了）`` の形。
    """
    headers = _name_columns(csv_paths, last_column, _parse_renames(rename_texts))
    columns = _collect_columns(headers)
    if last_column and last_column not in columns:
        raise ComkenError(
            f"最後の列「{last_column}」がどの Excel にもありません。ある列: {columns}\n"
            "対処: config.ini の LAST_COLUMN を、Excel の見出しと同じ文字にしてください。"
        )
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
        for row in _iter_rows(headers, columns):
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


def _parse_renames(texts: Sequence[str]) -> dict[int, tuple[str, str]]:
    """``BK: 備考 → 備考（完了）`` を、列番号 → （今の見出し, 新しい見出し）にする。"""
    renames = {}
    for text in texts:
        letter, colon, names = text.partition(":")
        old, arrow, new = names.partition("→")
        if not colon or not arrow or not new.strip():
            raise ComkenError(
                f"RENAME_COLUMNS の書き方が違います: {text}\n"
                "対処: 「BK: 今の見出し → 新しい見出し」の形で書いてください。"
            )
        renames[column_number(letter.strip())] = (old.strip(), new.strip())
    return renames


def _name_columns(
    csv_paths: Sequence[Path], last_column: str, renames: dict[int, tuple[str, str]]
) -> dict[Path, list[str]]:
    """CSV ごとに、付け替えと切り落としを済ませた見出しを返す。"""
    headers: dict[Path, list[str]] = {}
    used_renames: set[int] = set()
    errors = []
    for path in csv_paths:
        names: list[str] = []
        for number, header_name in enumerate(_read_header(path), start=1):
            name = header_name
            # 列がずれた Excel で別の列の名前を変えないよう、今の見出しも合うときだけ変える
            if number in renames and renames[number][0] == name:
                name = renames[number][1]
                used_renames.add(number)
            # 同じ見出しは、左から「金額」「金額_2」「金額_3」にする
            base_name, count = name, 1
            while name and name in names:
                count += 1
                name = f"{base_name}_{count}"
            names.append(name)
            if name == last_column:
                break
        blanks = [get_column_letter(number) for number, name in enumerate(names, 1) if not name]
        if blanks:
            errors.append(f"{path.stem}: {', '.join(blanks)} 列")
        headers[path] = names
    if errors:
        raise ComkenError(
            "見出しが空の列があります。\n"
            + "\n".join(errors)
            + "\n対処: config.ini の RENAME_COLUMNS に「BK:  → 新しい見出し」の形で名前を書くか、"
            "LAST_COLUMN でその列より左を最後にしてください。"
        )
    unused = [
        f"{get_column_letter(number)}: {renames[number][0]}"
        for number in renames
        if number not in used_renames
    ]
    if unused:
        raise ComkenError(
            f"RENAME_COLUMNS に書いた列と見出しの組が、どの Excel にもありません: {unused}\n"
            "対処: 列記号と今の見出しを、Excel と同じにしてください。"
        )
    return headers


def _collect_columns(headers: dict[Path, list[str]]) -> list[str]:
    """全部の Excel の見出しを集める。途中から出てきた列は右端に足す。"""
    excel_names: dict[str, list[str]] = {}
    for path, names in headers.items():
        for column in names:
            excel_names.setdefault(column, []).append(path.stem)
    # 見出しの名前が変わると 2 つの列に分かれるので、一部の Excel にしか無い列を知らせる
    for column, names in excel_names.items():
        if len(names) < len(headers):
            logger.warning(
                "列「%s」があるのは %d 件中 %d 件の Excel だけです（%s から %s まで）。"
                "無い Excel の行は空欄にしました",
                column,
                len(headers),
                len(names),
                names[0],
                names[-1],
            )
    return list(excel_names)


def _iter_rows(headers: dict[Path, list[str]], columns: list[str]) -> Iterator[list[str]]:
    for path, names in headers.items():
        # 列の並びや数が違う Excel もあるので、見出しの名前で合わせる
        order = [names.index(column) if column in names else None for column in columns]
        with path.open(encoding=CSV_ENCODING, newline="") as file:
            reader = csv.reader(file)
            next(reader)
            for row in reader:
                kept = ["" if index is None else row[index] for index in order]
                # 切り落とした列にしか値が無い行は、明細ではないので除く
                if any(kept):
                    yield kept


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
