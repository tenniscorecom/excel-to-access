"""速い読み取りが、openpyxl の普通の読み取りと同じ値を返すことを確かめる。"""

import datetime
import zipfile
from pathlib import Path

import pytest
from comken.exceptions import ComkenError
from openpyxl import Workbook, load_workbook

from src import sheet

_MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
# Excel が書く形のうち、openpyxl では作れないもの
_SHARED_STRINGS = (
    f"<sst {_MAIN}><si><t>普通</t></si>"
    "<si><r><t>太字</t></r><r><t xml:space='preserve'> と普通</t></r></si>"
    "<si><t>東京</t><rPh sb='0' eb='2'><t>トウキョウ</t></rPh></si></sst>"
)
_EXCEL_ROWS = """
<row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="s"><v>1</v></c></row>
<row r="3" spans="1:3"><c r="B3" t="s"><v>2</v></c><c r="C3"><f>1+1</f><v>2</v></c></row>
<row r="4"><c r="A4" t="str"><f>""</f><v></v></c><c r="B4" t="e"><v>#N/A</v></c></row>
<row><c t="b"><v>1</v></c><c><v>1.5E3</v></c><c s="9"/></row>
"""


def _read_by_openpyxl(path: Path, header_row: int) -> list[list[object]]:
    book = load_workbook(path, read_only=True, data_only=True)
    rows: list[list[object]] = [
        list(row) for row in book["明細"].iter_rows(min_row=header_row, values_only=True)
    ]
    book.close()
    return [row for row in rows if any(value is not None for value in row)]


def _fill(rows: list[list[object]], width: int) -> list[list[object]]:
    return [[*row, *[None] * (width - len(row))] for row in rows]


def _write_excel_form(path: Path, rows: str) -> None:
    """Excel が保存したのと同じ、共有文字列を使う形のファイルを作る。"""
    base = path.with_suffix(".base.xlsx")
    workbook = Workbook()
    workbook.worksheets[0].title = "明細"
    workbook.save(base)
    with zipfile.ZipFile(base) as source, zipfile.ZipFile(path, "w") as target:
        for name in source.namelist():
            text = source.read(name).decode()
            if name == "[Content_Types].xml":
                text = text.replace(
                    "</Types>",
                    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/'
                    'vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>',
                )
            elif name == "xl/worksheets/sheet1.xml":
                text = f"<worksheet {_MAIN}><sheetData>{rows}</sheetData></worksheet>"
            target.writestr(name, text)
        target.writestr("xl/sharedStrings.xml", _SHARED_STRINGS)


class TestReadSheet:
    def test_same_values_as_openpyxl(self, tmp_path):
        """日付・時刻・小数・真偽値・空のセルと行があっても、値も型も同じ。"""
        workbook = Workbook()
        worksheet = workbook.worksheets[0]
        worksheet.title = "明細"
        now = datetime.datetime(2025, 4, 1, 12, 34, 56)  # noqa: DTZ001
        for row in [
            ["捨てる行"],
            ["番号", "日時", "時刻", "経過", "小数", "真偽", "文字"],
            ["001", now, now.time(), datetime.timedelta(hours=30), 0.1, True, "a\nb"],
            [],
            [1, now.date(), None, None, -1e-10, False, "<&>"],
            [None, None, 5],
        ]:
            worksheet.append(row)
        worksheet["B7"] = 45000.5
        worksheet["B7"].number_format = "yyyy年m月d日"
        worksheet["C7"] = 0.5
        worksheet["C7"].number_format = "0%"
        path = tmp_path / "a.xlsx"
        workbook.save(path)

        rows = _fill(sheet.read_sheet(path, "明細", 2, ["文字"]), 7)

        assert repr(rows) == repr(_read_by_openpyxl(path, 2))
        assert len(rows) == 5

    def test_reads_form_saved_by_excel(self, tmp_path):
        """共有文字列・ふりがな・計算済みの数式・位置の書いていないセルを読む。"""
        path = tmp_path / "a.xlsx"
        _write_excel_form(path, _EXCEL_ROWS)

        rows = _fill(sheet.read_sheet(path, "明細", 1, ["太字と普通"]), 3)

        assert rows == [
            ["普通", None, "太字 と普通"],
            [None, "東京", 2],
            [None, "#N/A", None],
            [True, 1500.0, None],
        ]

    def test_uncalculated_formula_is_calculated_by_excel(self, tmp_path, monkeypatch):
        """計算結果の無い数式は空欄にせず、Excel を使う comken の読み取りに任せる。"""
        path = tmp_path / "a.xlsx"
        _write_excel_form(path, '<row r="1"><c r="A1"><f>1+1</f></c></row>')
        monkeypatch.setattr(sheet, "Excel", _FakeExcel)

        assert sheet.read_sheet(path, "明細", 1, ["番号"]) == [["番号"], [2]]

    def test_missing_sheet_shows_names(self, tmp_path):
        path = tmp_path / "a.xlsx"
        _write_excel_form(path, "")

        with pytest.raises(ComkenError, match=r"「無い」.*明細"):
            sheet.read_sheet(path, "無い", 1, ["番号"])


class _FakeExcel:
    """計算し終えた値を返す Excel。"""

    def __init__(self, path: Path, read_only: bool) -> None:
        self._computed = self

    def __enter__(self) -> "_FakeExcel":
        return self

    def __exit__(self, *args: object) -> None:
        pass

    def _read_computed_rows(self, sheet_name: str, min_row: int) -> list[tuple[object, ...]]:
        return [("番号", "右の列"), (2, "右の列"), (None, "右の列")]
