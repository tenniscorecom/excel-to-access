"""src/sheet.py — Excel の 1 シートの値を速く読む。

openpyxl の普通の読み方は、値と数式で同じシートを 2 回読み、1 セルごとに辞書を作る。
ここでは 1 回だけ読み、ほとんどを占める文字と数値はその場で取り出す（読む時間は 3 分の 1 ほど）。
残りの日付・真偽値・エラー値などは openpyxl の読み取りをそのまま使うので、値は変わらない。

``read_table()`` は、読んだ Excel を見出しと行の並び（値は全部文字）で返す。
"""

import unicodedata
from collections.abc import Sequence
from pathlib import Path
from typing import Any
from xml.etree.ElementTree import Element, ParseError, iterparse
from zipfile import BadZipFile

from comken.core.columns import column_number
from comken.exceptions import ComkenError
from comken.toolbox.excel import Excel
from openpyxl.reader.excel import ExcelReader
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet._reader import WorkSheetParser
from openpyxl.xml.constants import SHARED_STRINGS, SHEET_MAIN_NS

_ROW, _VALUE, _FORMULA, _STRING, _RUN, _TEXT = (
    f"{{{SHEET_MAIN_NS}}}{name}" for name in ("row", "v", "f", "si", "r", "t")
)

# Excel の 1 シートに置ける列数。見出しの行だけは、最後の列を探すために右端まで読む
EXCEL_MAX_COLUMNS = 16384


class UncalculatedError(Exception):
    """計算結果が入っていない数式がある（Excel 以外のソフトが書いたファイル）。"""


class _BookReader(ExcelReader):
    """文字の一覧（sharedStrings）を速く読む ExcelReader。"""

    def read_strings(self) -> None:
        part = self.package.find(SHARED_STRINGS)
        if part is None:
            return
        with self.archive.open(part.PartName.lstrip("/")) as source:
            for _, element in iterparse(source):
                if element.tag == _STRING:
                    self.shared_strings.append(_shared_text(element))
                    element.clear()


def read_sheet(
    path: Path, sheet_name: str, header_row: int, last_names: Sequence[str]
) -> list[list[object]]:
    """``header_row`` 行目から下を、見出しが ``last_names`` のどれかの列まで読んで返す。

    その範囲が空の行は除く。行の長さはそろっていない。
    """
    try:
        return _read_values(path, sheet_name, header_row, last_names)
    except (BadZipFile, InvalidFileException, ParseError) as error:
        # 中の XML が途中で切れているもの（コピー中に読んだときなど）も、開けない Excel にする
        raise ComkenError(
            "Excel のファイルとして開けません。Excel で開けるか確かめてください。"
        ) from error
    except UncalculatedError:
        # Excel を動かして計算させる（遅いが、こうしないと値が分からない）
        with Excel(path, read_only=True) as book:
            computed_rows = book._computed._read_computed_rows(sheet_name, header_row)
        rows = [row for row in computed_rows if _has_value(row)]
        column_count = _count_columns(rows[0] if rows else (), last_names)
        return [list(row[:column_count]) for row in rows if _has_value(row[:column_count])]


def read_table(
    path: Path, sheet_name: str, header_row: int, last_names: Sequence[str]
) -> tuple[list[str], list[list[str]]]:
    """Excel の 1 シートを、見出しと行の並びで返す。値は全部文字。

    見出しのセル内改行は除き、最後の列の見出しは ``last_names[0]`` にそろえる。
    どの行も同じ列数になるよう、一番長い行に合わせて空欄を足す。
    """
    rows = read_sheet(path, sheet_name, header_row, last_names)
    if not rows:
        raise ComkenError(f"シート「{sheet_name}」の {header_row} 行目より下が空です。")
    # 見出しのセル内改行は、Access の列名に使えない
    header = ["" if name is None else "".join(str(name).splitlines()) for name in rows[0]]
    # 最後の列は Excel によって言い方が違うことがあるので、1 つ目の名前にそろえる
    header[-1] = last_names[0]
    # どの行も同じ列数になるよう、一番長い行に合わせて空欄を足す
    width = max(map(len, rows))
    header = [*header, *[""] * (width - len(header))]
    values = [[_to_text(value) for value in row] for row in rows[1:]]
    return header, [[*row, *[""] * (width - len(row))] for row in values]


def _to_text(value: object) -> str:
    """Excel の値を文字にする（表に入れるときと同じ形）。"""
    if value is None:
        return ""
    return str(value)


def _count_columns(header: Sequence[object], last_names: Sequence[str]) -> int:
    """見出しの行から最後の列を探し、左から何列を読むかを返す。"""
    wanted = {normalize_name(name) for name in last_names}
    for number, name in enumerate(header, start=1):
        if name is not None and normalize_name(str(name)) in wanted:
            return number
    raise ComkenError(
        f"最後の列の見出し {list(last_names)} がありません。この Excel での見出しを、"
        "config.ini の [EXCEL] LAST_COLUMN_NAMES に書き足してください。"
    )


def normalize_name(name: str) -> str:
    # 見た目が同じ見出しを同じとみなすため、空白と改行を除き、全角と半角をそろえる
    return "".join(unicodedata.normalize("NFKC", name).split())


def _has_value(row: Sequence[object]) -> bool:
    # 右の数式だけが下まで貼ってある行は、読む範囲が空なので、明細とみなさない
    return any(value is not None and value != "" for value in row)


def _read_values(
    path: Path, sheet_name: str, header_row: int, last_names: Sequence[str]
) -> list[list[object]]:
    # Excel のファイルの中身は、XML が入った ZIP。openpyxl に開いてもらい、
    # シート 1 枚の XML だけを自分で読む
    reader = _BookReader(path, read_only=True, data_only=True)
    with reader.archive:
        reader.read()
        book: Any = reader.wb
        if sheet_name not in book.sheetnames:
            raise ComkenError(f"シート「{sheet_name}」がありません。あるシート: {book.sheetnames}")
        with book[sheet_name]._get_source() as source:
            # 日付など、自分で読まないセルを openpyxl に読んでもらうための準備
            parser = WorkSheetParser(
                source,
                reader.shared_strings,
                data_only=True,
                epoch=book.epoch,
                date_formats=book._date_formats,
                timedelta_formats=book._timedelta_formats,
            )
            rows: list[list[object]] = []
            row_number = 0
            column_count = EXCEL_MAX_COLUMNS
            for _, element in iterparse(source):
                if element.tag != _ROW:
                    continue
                # 行番号が書いていないファイルもあるので、そのときは前の行の次とみなす
                row_number = int(element.get("r", row_number + 1))
                if row_number >= header_row:
                    row = _read_row(element, parser, column_count)
                    # 最初の行が見出し。どこまで読むかは Excel ごとにここで決まる
                    if not rows and _has_value(row):
                        column_count = _count_columns(row, last_names)
                        row = row[:column_count]
                    if _has_value(row):
                        rows.append(row)
                # 読み終えた行はすぐに捨てて、メモリを使い過ぎないようにする
                element.clear()
            return rows


def _read_row(element: Element, parser: WorkSheetParser, column_count: int) -> list[object]:
    row: list[object] = []
    strings = parser.shared_strings
    date_formats = parser.date_formats
    for cell in element:
        # 空のセルは書かれていないことがあるので、列記号（「BK12」の BK）で位置を合わせる
        reference = cell.get("r")
        if reference is not None:
            blank_count = column_number(reference.rstrip("0123456789")) - 1 - len(row)
        else:
            blank_count = 0
        # 読む範囲より右へ出たら、この行は終わり（右の数式が計算されていなくても困らない）
        if len(row) + blank_count >= column_count:
            break
        if blank_count:
            row.extend([None] * blank_count)

        # kind はセルの種類（s: 文字の一覧の番号、n: 数値）。値は最後の <v> に入っている
        kind = cell.get("t", "n")
        last = cell[-1] if len(cell) else None
        text = last.text if last is not None and last.tag == _VALUE else None
        # 文字。値は「文字の一覧の何番目か」なので、一覧から引く
        if text and kind == "s":
            row.append(strings[int(text)])
        elif text and kind == "n" and int(cell.get("s", 0)) not in date_formats:
            row.append(float(text) if "." in text or "E" in text or "e" in text else int(text))
        elif last is None:
            row.append(None)
        else:
            if cell.find(_FORMULA) is not None and cell.find(_VALUE) is None:
                raise UncalculatedError
            row.append(parser.parse_cell(cell)["value"])
    return row


def _shared_text(element: Element) -> str:
    # 途中で書式が変わる文字は <r> に分かれている。ふりがな（<rPh>）は入れない
    parts = [element, *element.findall(_RUN)]
    text = "".join(node.text or "" for part in parts for node in part.findall(_TEXT))
    return text.replace("x005F_", "")
