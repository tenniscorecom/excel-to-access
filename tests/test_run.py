"""年度の Excel → CSV → Access の流れを、本物の Excel ファイルと偽の Access で確かめる。"""

import csv
import datetime
import os
from pathlib import Path

import pytest
from comken import Config
from comken.exceptions import ComkenError
from comken.runtime import dry_run
from openpyxl import Workbook

from src import merge, run

# 右端の 2 列は切り落とす列（見出しが空・重複）
HEADERS = ["番号", "受付日", "金額", None, "金額"]
DAY = datetime.datetime(2025, 4, 1)  # noqa: DTZ001  # Excel の日時はタイムゾーンを持たない


def _make_excel(path: Path, rows: list[list[object]], headers: list[str | None] = HEADERS) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "明細"
    for row in [headers, *rows]:
        sheet.append(row)
    workbook.create_sheet("使わないシート").append(["関係ない"])
    workbook.save(path)


class _FakeAccess:
    """渡された CSV の行数を返すだけの Access。"""

    result: str | None = None
    calls: list[tuple[str, str]]

    def __init__(self, path: Path, local_copy: bool) -> None:
        # 一時コピーを開くと、結果が元の Access に残らない
        assert local_copy is False

    def __enter__(self) -> "_FakeAccess":
        return self

    def __exit__(self, *args: object) -> None:
        pass

    def run_function(self, name: str, year: str, folder: str) -> str:
        type(self).calls.append((name, year))
        return type(self).result or str(sum(len(rows) for rows in _read_year(Path(folder))))


def _read_year(year_folder: Path) -> list[list[dict[str, str]]]:
    tables = []
    for path in sorted(year_folder.glob("*.csv")):
        with path.open(encoding="utf-8-sig", newline="") as file:
            tables.append(list(csv.DictReader(file)))
    return tables


def _read_numbers(year_folder: Path) -> dict[str, list[str]]:
    names = sorted(path.stem for path in year_folder.glob("*.csv"))
    return {
        name: [row["番号"] for row in rows]
        for name, rows in zip(names, _read_year(year_folder), strict=True)
    }


@pytest.fixture
def project(tmp_path, monkeypatch):
    (tmp_path / "結果.accdb").write_bytes(b"")
    (tmp_path / "config.ini").write_text(
        "[FILES]\nINPUT_FOLDER = ./input/2025年度\nOUTPUT_FOLDER = ./output\n"
        "ACCESS_PATH = ./結果.accdb\n[EXCEL]\nSHEET_NAME = 明細\nHEADER_ROW = 1\n"
        "DATE_COLUMN = 受付日\nLAST_COLUMN = 金額\n"
        "RENAME_COLUMNS = [A: 番号 → 受付番号]\n",
        encoding="utf-8",
    )
    monkeypatch.setattr(run, "config", Config(tmp_path / "config.ini"))
    monkeypatch.setattr(run, "AccessDatabase", _FakeAccess)
    monkeypatch.setattr(_FakeAccess, "calls", [], raising=False)
    monkeypatch.setattr(_FakeAccess, "result", None)
    return tmp_path


class TestRun:
    def test_merges_sheet_of_all_excels(self, project):
        """中のフォルダの Excel も含めて 1 つの CSV にし、Access に渡す。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "a.xlsx", [["001", DAY, 100], ["A03", DAY, "1,500"]])
        _make_excel(folder / "下期/a.xlsx", [["002", DAY, -5]])
        (folder / "~$a.xlsx").write_bytes(b"lock")

        run.run()

        (rows,) = _read_year(project / "output/2025年度")
        assert [list(row.values()) for row in rows] == [
            ["001", "2025-04-01 00:00:00", "100"],
            ["A03", "2025-04-01 00:00:00", "1,500"],
            ["002", "2025-04-01 00:00:00", "-5"],
        ]
        assert _FakeAccess.calls == [("ImportYear", "2025年度")]

    def test_second_run_reads_only_changed_excel(self, project, monkeypatch):
        """変わった Excel だけ読み直し、消えた Excel の行は残さない。"""
        folder = project / "input/2025年度"
        for name in ("a", "b", "c"):
            _make_excel(folder / f"{name}.xlsx", [[name, DAY, 1]])
        run.run()
        converted = {
            path.stem: path.stat().st_ino for path in (project / "output").rglob("*.xlsx.csv")
        }

        _make_excel(folder / "b.xlsx", [["b2", DAY, 1]])
        later = (folder / "b.xlsx").stat().st_mtime + 10
        os.utime(folder / "b.xlsx", (later, later))
        (folder / "c.xlsx").unlink()
        run.run()

        (rows,) = _read_year(project / "output/2025年度")
        assert [row["受付番号"] for row in rows] == ["a", "b2"]
        after = {path.stem: path.stat().st_ino for path in (project / "output").rglob("*.xlsx.csv")}
        assert after["a.xlsx"] == converted["a.xlsx"]
        assert after["b.xlsx"] != converted["b.xlsx"]

    def test_broken_excel_stops_before_merge(self, project):
        """読めない Excel があれば全部の名前を出して止まり、欠けた年度の CSV は作らない。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "a.xlsx", [["001", DAY, 100]])
        (folder / "壊れ1.xlsx").write_bytes(b"x")
        (folder / "壊れ2.xlsx").write_bytes(b"x")

        with pytest.raises(ComkenError, match="2 件") as error:
            run.run()

        assert "壊れ1" in str(error.value)
        assert "壊れ2" in str(error.value)
        assert _read_year(project / "output/2025年度") == []
        assert _FakeAccess.calls == []

    @pytest.mark.parametrize("result", ["0", "ImportYear: クエリがありません"])
    def test_access_failure_stops(self, project, monkeypatch, result):
        """Access の行数が足りない・エラーの文が返ったときは成功にしない。"""
        _make_excel(project / "input/2025年度/a.xlsx", [["001", DAY, 100]])
        monkeypatch.setattr(_FakeAccess, "result", result)

        with pytest.raises(ComkenError, match=result):
            run.run()

    def test_dry_run_writes_nothing(self, project):
        _make_excel(project / "input/2025年度/a.xlsx", [["001", DAY, 100]])

        with dry_run():
            run.run()

        assert not (project / "output").exists()
        assert _FakeAccess.calls == []


def _merge(
    csv_paths: list[Path],
    year_folder: Path,
    date_column: str,
    last_column: str = "",
    renames: tuple[str, ...] = (),
) -> int:
    return merge.merge_csvs(csv_paths, year_folder, date_column, last_column, renames)


class TestMergeCsvs:
    @staticmethod
    def _make_csv(path: Path, text: str) -> Path:
        path.write_text(text, encoding="utf-8-sig", newline="")
        return path

    def test_splits_by_quarter_and_removes_old_files(self, tmp_path):
        """日付の四半期で分け、読めない日付の行も捨てない。無くなった期間の CSV は残さない。"""
        year_folder = tmp_path / "2025年度"
        year_folder.mkdir()
        # 1 つの Excel に複数の期間が混ざり、別の Excel に同じ期間の続きがある
        first = self._make_csv(
            tmp_path / "a.csv",
            "番号,受付日\r\n1,2025-04-01 00:00:00\r\n2,2025-06-30 23:59:59\r\n"
            "3,2025/7/1\r\n4,\r\n5,未定\r\n",
        )
        second = self._make_csv(
            tmp_path / "b.csv",
            "番号,受付日\r\n6,2025-05-10 09:00:00\r\n7,2025-12-31\r\n8,2026-03-31\r\n",
        )

        assert _merge([first, second], year_folder, "受付日") == 8

        assert _read_numbers(year_folder) == {
            "2025年04-06月": ["1", "2", "6"],
            "2025年07-09月": ["3"],
            "2025年10-12月": ["7"],
            "2026年01-03月": ["8"],
            "日付なし": ["4", "5"],
        }
        schema = (year_folder / "schema.ini").read_text(encoding="cp932")
        for path in year_folder.glob("*.csv"):
            assert f"[{path.name}]" in schema

        _merge([second], year_folder, "受付日")
        assert "日付なし" not in _read_numbers(year_folder)

    def test_unknown_date_column_stops(self, tmp_path):
        source = self._make_csv(tmp_path / "a.csv", "番号,受付日\r\n1,2025-04-01\r\n")

        with pytest.raises(ComkenError, match="DATE_COLUMN"):
            _merge([source], tmp_path, "受付日時")

    def test_adds_different_columns_to_the_right(self, tmp_path, caplog):
        """見出しの並び・過不足が Excel ごとに違っても、名前で合わせて全部の列を残す。"""
        year_folder = tmp_path / "2025年度"
        year_folder.mkdir()
        first = self._make_csv(tmp_path / "a.csv", "番号,受付日,金額\r\n1,2025-04-01,100\r\n")
        added = self._make_csv(tmp_path / "b.csv", "備考,受付日,番号\r\nx,2025-04-02,2\r\n")
        # 別の四半期の CSV も同じ列にする（Access のクエリが途中で止まらないように）
        other = self._make_csv(tmp_path / "c.csv", "番号,受付日\r\n3,2025-07-01\r\n")

        _merge([first, added, other], year_folder, "受付日")

        rows = [list(row.items()) for table in _read_year(year_folder) for row in table]
        assert rows == [
            [("番号", "1"), ("受付日", "2025-04-01"), ("金額", "100"), ("備考", "")],
            [("番号", "2"), ("受付日", "2025-04-02"), ("金額", ""), ("備考", "x")],
            [("番号", "3"), ("受付日", "2025-07-01"), ("金額", ""), ("備考", "")],
        ]
        assert "列「備考」があるのは 3 件中 1 件" in caplog.text
        assert "列「番号」" not in caplog.text

    def test_renames_by_column_letter_and_cuts_right_side(self, tmp_path):
        """列記号で付け替え、残りの同じ見出しは番号を付け、最後の列より右は捨てる。"""
        year_folder = tmp_path / "2025年度"
        year_folder.mkdir()
        first = self._make_csv(
            tmp_path / "a.csv",
            "受付日,備考,備考,備考,最後,,備考\r\n2025-04-01,い,ろ,は,に,ほ,へ\r\n,,,,,,欄外\r\n",
        )
        # 列がずれて C 列が別の見出しの Excel では、付け替えない
        shifted = self._make_csv(
            tmp_path / "b.csv", "受付日,備考,追加,最後,メモ\r\n2025-04-02,い,ろ,は,に\r\n"
        )

        _merge([first, shifted], year_folder, "受付日", "最後", ("C: 備考 → 完了備考",))

        assert _read_year(year_folder)[0] == [
            {
                "受付日": "2025-04-01",
                "備考": "い",
                "完了備考": "ろ",
                "備考_2": "は",
                "最後": "に",
                "追加": "",
            },
            {
                "受付日": "2025-04-02",
                "備考": "い",
                "完了備考": "",
                "備考_2": "",
                "最後": "は",
                "追加": "ろ",
            },
        ]

    @pytest.mark.parametrize(
        ("last_column", "renames", "message"),
        [
            ("無い列", (), "LAST_COLUMN"),
            ("", (), "見出しが空の列があります.*\n.*C 列"),
            ("備考", ("B: 違う見出し → x",), "どの Excel にもありません"),
            ("備考", ("B 備考",), "書き方が違います"),
        ],
    )
    def test_wrong_column_settings_stop(self, tmp_path, last_column, renames, message):
        text = "受付日,備考,\r\n2025-04-01,x,y\r\n"
        if last_column == "無い列":
            text = "受付日,備考\r\n2025-04-01,x\r\n"
        source = self._make_csv(tmp_path / "a.csv", text)

        with pytest.raises(ComkenError, match=message):
            _merge([source], tmp_path, "受付日", last_column, renames)

    def test_schema_uses_memo_only_for_long_columns(self, tmp_path):
        """255 文字を超える列だけ長いテキストにする（短いテキストだと後ろが切れる）。"""
        year_folder = tmp_path / "2025年度"
        year_folder.mkdir()
        source = self._make_csv(tmp_path / "a.csv", f"番号,受付日,備考\r\n001,,{'あ' * 256}\r\n")

        _merge([source], year_folder, "受付日")

        schema = (year_folder / "schema.ini").read_text(encoding="cp932")
        assert 'Col1="番号" Text Width 255' in schema
        assert 'Col3="備考" Memo' in schema
