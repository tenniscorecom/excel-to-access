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

# 右端の 2 列は読まない列（見出しが空・重複）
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


def _read_column(year_folder: Path, column: str) -> dict[str, list[str]]:
    names = sorted(path.stem for path in year_folder.glob("*.csv"))
    return {
        name: [row[column] for row in rows]
        for name, rows in zip(names, _read_year(year_folder), strict=True)
    }


def _set_input(monkeypatch: pytest.MonkeyPatch, project: Path, folder: Path) -> None:
    # Config は同じパスを読み直さないので、別のファイルに書く
    text = (project / "config.ini").read_text(encoding="utf-8")
    text = text.replace("./input/2025年度", str(folder))
    path = project / "別の入力.ini"
    path.write_text(text, encoding="utf-8")
    monkeypatch.setattr(run, "config", Config(path))


@pytest.fixture
def project(tmp_path, monkeypatch):
    (tmp_path / "結果.accdb").write_bytes(b"")
    (tmp_path / "config.ini").write_text(
        "[FILES]\nINPUT_FOLDER = ./input/2025年度\n", encoding="utf-8"
    )
    monkeypatch.setattr(run, "OUTPUT_FOLDER", tmp_path / "output")
    monkeypatch.setattr(run, "ACCESS_PATH", tmp_path / "結果.accdb")
    monkeypatch.setattr(run, "LAST_COLUMN", "C")
    monkeypatch.setattr(run, "RENAME_COLUMNS", {"A": "受付番号"})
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

    def test_ignores_everything_right_of_last_column(self, project, caplog):
        """見出しの文字が違っても C 列で切り、右に貼った数式と、数式だけの行は読まない。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "a.xlsx", [["1", DAY, 100, "=1+1", "x"], [None, None, None, "=1+1"]])
        _make_excel(
            folder / "b.xlsx", [["2", DAY, 200, "=1+1"]], ["番号", "受付日", "金額（税込）", "関数"]
        )

        run.run()

        (rows,) = _read_year(project / "output/2025年度")
        assert [list(row.items()) for row in rows] == [
            [
                ("受付番号", "1"),
                ("受付日", "2025-04-01 00:00:00"),
                ("金額", "100"),
                ("金額（税込）", ""),
            ],
            [
                ("受付番号", "2"),
                ("受付日", "2025-04-01 00:00:00"),
                ("金額", ""),
                ("金額（税込）", "200"),
            ],
        ]
        # 列のずれかもしれないので、最後の列の見出しが違うことを知らせる
        assert "C 列の元の見出しが、Excel によって違います" in caplog.text

    def test_changing_last_column_reads_again(self, project, monkeypatch):
        _make_excel(project / "input/2025年度/a.xlsx", [["1", DAY, 100]])
        run.run()

        monkeypatch.setattr(run, "LAST_COLUMN", "B")
        run.run()

        (rows,) = _read_year(project / "output/2025年度")
        assert list(rows[0]) == ["受付番号", "受付日"]

    def test_header_text_in_last_column_stops_before_reading(self, project, monkeypatch):
        _make_excel(project / "input/2025年度/a.xlsx", [["1", DAY, 100]])
        monkeypatch.setattr(run, "LAST_COLUMN", "金額")

        with pytest.raises(ComkenError, match="列記号"):
            run.run()

        assert not (project / "output").exists()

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

    def test_folder_of_years_runs_every_year(self, project, monkeypatch):
        """中に年度のフォルダがあれば全部の年度を処理し、列はどの年度でもそろえる。"""
        past = project / "過去分"
        _make_excel(past / "2022年度/売上_20220401.xlsx", [["1", DAY, 10]])
        _make_excel(past / "2022年度/売上_20230331.xlsx", [["2", DAY, 20]])
        added: list[str | None] = ["番号", "受付日", "追加", "金額"]
        _make_excel(past / "23年度/下期/売上_20231001.xlsx", [["3", DAY, "x", 30]], added)
        _set_input(monkeypatch, project, past)

        run.run()

        first = project / "output/2022年度"
        second = project / "output/23年度"
        assert _read_column(first, "受付番号") == {
            "2022年04-06月": ["1"],
            "2023年01-03月": ["2"],
        }
        assert _read_column(second, "受付番号") == {"2023年10-12月": ["3"]}
        assert _read_column(first, "追加") == {"2022年04-06月": [""], "2023年01-03月": [""]}
        assert _read_column(second, "追加") == {"2023年10-12月": ["x"]}
        schema = (first / "schema.ini").read_text(encoding="cp932")
        assert "[2023年01-03月.csv]" in schema
        assert "[2023年10-12月.csv]" not in schema
        assert _FakeAccess.calls == [("ImportYear", "2022年度"), ("ImportYear", "23年度")]

    def test_excel_outside_year_folders_stops(self, project, monkeypatch):
        """年度のフォルダに入れ忘れた Excel は、黙って飛ばさずに知らせる。"""
        past = project / "過去分"
        _make_excel(past / "2022年度/a.xlsx", [["1", DAY, 10]])
        _make_excel(past / "入れ忘れ.xlsx", [["2", DAY, 20]])
        _set_input(monkeypatch, project, past)

        with pytest.raises(ComkenError, match="入れ忘れ"):
            run.run()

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
    last_column: str = "A",
    renames: dict[str, str] | None = None,
) -> int:
    return merge.merge_csvs({year_folder: csv_paths}, last_column, renames or {})[year_folder]


class TestMergeCsvs:
    @staticmethod
    def _make_csv(path: Path, text: str) -> Path:
        path.write_text(text, encoding="utf-8-sig", newline="")
        return path

    def test_splits_by_date_in_file_name_and_removes_old_files(self, tmp_path, caplog):
        """ファイル名の日付で分け、日付が無い Excel の行も捨てない。無くなった期間は残さない。"""
        year_folder = tmp_path / "2025年度"
        year_folder.mkdir()
        # 行の受付日は見ない（どれも別の四半期の日付にしてある）
        names = ["売上_20250401", "売上_2025-06-30", "20250701", "20260331", "控え"]
        sources = [
            self._make_csv(tmp_path / f"{name}.xlsx.csv", f"番号,受付日\r\n{number},2025-12-31\r\n")
            for number, name in enumerate(names, start=1)
        ]

        assert _merge(sources, year_folder) == 5

        assert _read_column(year_folder, "番号") == {
            "2025年04-06月": ["1", "2"],
            "2025年07-09月": ["3"],
            "2026年01-03月": ["4"],
            "日付なし": ["5"],
        }
        assert "控え.xlsx" in caplog.text
        schema = (year_folder / "schema.ini").read_text(encoding="cp932")
        for path in year_folder.glob("*.csv"):
            assert f"[{path.name}]" in schema

        _merge(sources[:1], year_folder)
        assert list(_read_column(year_folder, "番号")) == ["2025年04-06月"]

    def test_adds_different_columns_to_the_right(self, tmp_path, caplog):
        """見出しの並び・過不足が Excel ごとに違っても、名前で合わせて全部の列を残す。"""
        year_folder = tmp_path / "2025年度"
        year_folder.mkdir()
        first = self._make_csv(
            tmp_path / "20250401.csv", "番号,受付日,金額\r\n1,2025-04-01,100\r\n"
        )
        added = self._make_csv(tmp_path / "20250402.csv", "備考,受付日,番号\r\nx,2025-04-02,2\r\n")
        # 別の四半期の CSV も同じ列にする（Access のクエリが途中で止まらないように）
        other = self._make_csv(tmp_path / "20250701.csv", "番号,受付日\r\n3,2025-07-01\r\n")

        _merge([first, added, other], year_folder)

        rows = [list(row.items()) for table in _read_year(year_folder) for row in table]
        assert rows == [
            [("番号", "1"), ("受付日", "2025-04-01"), ("金額", "100"), ("備考", "")],
            [("番号", "2"), ("受付日", "2025-04-02"), ("金額", ""), ("備考", "x")],
            [("番号", "3"), ("受付日", "2025-07-01"), ("金額", ""), ("備考", "")],
        ]
        assert "列「備考」があるのは 3 件中 1 件" in caplog.text
        assert "列「番号」" not in caplog.text

    def test_renames_by_column_letter(self, tmp_path, caplog):
        """列記号で付け替え、残りの同じ見出しは番号を付ける。"""
        caplog.set_level("INFO")
        year_folder = tmp_path / "2025年度"
        year_folder.mkdir()
        first = self._make_csv(
            tmp_path / "a.csv",
            "受付日,備考,備考,備考,備考,最後\r\n2025-04-01,い,ろ,は,に,ほ\r\n",
        )
        # C 列の元の見出しが違う Excel も同じ名前にし、列のずれに気づけるよう警告する
        other = self._make_csv(
            tmp_path / "b.csv", "受付日,備考,コメント,最後\r\n2025-04-02,い,ろ,は\r\n"
        )

        _merge([first, other], year_folder, "A", {"B": "受付備考", "C": "完了備考"})

        assert _read_year(year_folder)[0] == [
            {
                "受付日": "2025-04-01",
                "受付備考": "い",
                "完了備考": "ろ",
                "備考": "は",
                "備考_2": "に",
                "最後": "ほ",
            },
            {
                "受付日": "2025-04-02",
                "受付備考": "い",
                "完了備考": "ろ",
                "備考": "",
                "備考_2": "",
                "最後": "は",
            },
        ]
        assert "B 列の見出し ['備考'] を「受付備考」に変えました" in caplog.text
        assert "B 列の元の見出しが" not in caplog.text
        assert "「備考」1 件（a など）、「コメント」1 件（b など）" in caplog.text

    def test_rename_gives_name_to_blank_header(self, tmp_path):
        year_folder = tmp_path / "2025年度"
        year_folder.mkdir()
        source = self._make_csv(tmp_path / "a.csv", "番号,\r\n1,x\r\n")

        _merge([source], year_folder, "B", {"B": "メモ"})

        assert _read_year(year_folder)[0] == [{"番号": "1", "メモ": "x"}]

    @pytest.mark.parametrize(
        ("renames", "message"),
        [
            ({}, "見出しが空の列があります.*\n.*C 列"),
            ({"C": "y", "D": "x"}, "D 列が、どの Excel にもありません"),
        ],
    )
    def test_wrong_column_settings_stop(self, tmp_path, renames, message):
        source = self._make_csv(tmp_path / "a.csv", "受付日,備考,\r\n2025-04-01,x,y\r\n")

        with pytest.raises(ComkenError, match=message):
            _merge([source], tmp_path, "C", renames)

    def test_schema_uses_memo_only_for_long_columns(self, tmp_path):
        """255 文字を超える列だけ長いテキストにする（短いテキストだと後ろが切れる）。"""
        year_folder = tmp_path / "2025年度"
        year_folder.mkdir()
        source = self._make_csv(tmp_path / "a.csv", f"番号,受付日,備考\r\n001,,{'あ' * 256}\r\n")

        _merge([source], year_folder)

        schema = (year_folder / "schema.ini").read_text(encoding="cp932")
        assert 'Col1="番号" Text Width 255' in schema
        assert 'Col3="備考" Memo' in schema
