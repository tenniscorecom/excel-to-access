"""src/load.py の明細の入れ方（行の有効期間・作り直し・並行読み）を確かめる。

本物の Excel と本物の SQLite を使う。
"""

import logging
import os
import sqlite3
from collections.abc import Mapping
from contextlib import closing
from pathlib import Path

import pytest
from comken.exceptions import ComkenError
from openpyxl import Workbook

from src import load

YEAR = "2025年度"


def _make_excel(path: Path, rows: list[list[object]], headers: list[str] | None = None) -> Path:
    """Excel 1 個を作る。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "明細"
    sheet.append(headers if headers is not None else ["番号", "金額"])
    for row in rows:
        sheet.append(row)
    workbook.save(path)
    return path


def _day_file(
    folder: Path, name: str, rows: list[list[object]], headers: list[str] | None = None
) -> tuple[str, Path]:
    """Excel 1 個を作り、「年度から見た相対パス」とファイルのパスを返す。"""
    path = _make_excel(folder / name, rows, headers)
    return name, path


def _load(
    files: Mapping[str, Path],
    database: Path,
    rename: Mapping[str, str | list[str]] | None = None,
) -> dict[str, int]:
    """Excel を年度フォルダにあるものとして SQLite に入れる。"""
    settings = load.ReadSettings(
        sheet_name="明細",
        header_row=1,
        last_names=("金額",),
        rename_columns=dict(rename or {}),
    )
    return load.load_years({YEAR: dict(files)}, settings, database)


def _read_rows(database: Path, name: str = "明細") -> list[dict[str, str]]:
    """SQLite の表を全部読み出す。"""
    with closing(sqlite3.connect(database)) as connection:
        connection.row_factory = sqlite3.Row
        rows = connection.execute(f'SELECT * FROM "{name}" ORDER BY rowid').fetchall()
    return [dict(row) for row in rows]


def _read_rowids(database: Path, name: str = "明細") -> list[int]:
    """SQLite の表の行の rowid を、並び順で返す。"""
    with closing(sqlite3.connect(database)) as connection:
        rows = connection.execute(f'SELECT rowid FROM "{name}" ORDER BY rowid').fetchall()
    return [row[0] for row in rows]


def _read_records(database: Path) -> list[tuple[str, str, int]]:
    """取込記録を全部読み出す（年度・日付・行数）。指紋は入れない。"""
    with closing(sqlite3.connect(database)) as connection:
        rows = connection.execute(
            'SELECT "年度", "日付", "行数" FROM "取込記録" ORDER BY "年度", "日付"'
        ).fetchall()
    return [(row[0], row[1], row[2]) for row in rows]


def _objects(database: Path, kind: str) -> list[str]:
    """SQLite の中の表（またはビュー・索引）の名前を、並び順で返す。"""
    with closing(sqlite3.connect(database)) as connection:
        rows = connection.execute(
            "SELECT name FROM sqlite_master WHERE type = ? ORDER BY name", (kind,)
        ).fetchall()
    return [row[0] for row in rows]


def _days(database: Path, date: str) -> list[tuple[str, ...]]:
    """ある日の全件（番号と金額）を、並びを問わずに取り出す。"""
    rows = _read_rows(database)
    return sorted(
        (row["番号"], row["金額"])
        for row in rows
        if row["初日"] <= date and (row["終了日"] == "" or date < row["終了日"])
    )


def _replace_excel(path: Path, rows: list[list[object]], headers: list[str] | None = None) -> None:
    """Excel を作り直して、指名が変わったことを分かるようにする。"""
    _make_excel(path, rows, headers)
    later = path.stat().st_mtime + 10
    os.utime(path, (later, later))


class TestDetailTable:
    def test_three_days_make_five_rows(self, tmp_path):
        """3 日分を入れると、行の有効期間どおりに 5 行になる。"""
        folder = tmp_path / "2025年度"
        files = dict(
            [
                _day_file(folder, "売上_20250401.xlsx", [["A", "1"], ["B", "2"], ["C", "3"]]),
                _day_file(folder, "売上_20250402.xlsx", [["A", "1"], ["B2", "2"], ["D", "4"]]),
                _day_file(folder, "売上_20250403.xlsx", [["A", "1"], ["B2", "2"], ["D", "4"]]),
            ]
        )
        database = tmp_path / "明細.sqlite"

        _load(files, database)

        rows = _read_rows(database)
        assert [(row["番号"], row["初日"], row["終了日"]) for row in rows] == [
            ("A", "2025-04-01", ""),
            ("B", "2025-04-01", "2025-04-02"),
            ("C", "2025-04-01", "2025-04-02"),
            ("B2", "2025-04-02", ""),
            ("D", "2025-04-02", ""),
        ]
        # 入れる順番どおりに並ぶ（A が 1 行目）
        assert _read_rowids(database) == [1, 2, 3, 4, 5]
        # 最初に出た Excel が「初出のExcel」に入る
        assert rows[0]["初出のExcel"] == "売上_20250401.xlsx"
        assert rows[3]["初出のExcel"] == "売上_20250402.xlsx"
        # 取込記録には日ごとに入る
        assert _read_records(database) == [
            (YEAR, "2025-04-01", 3),
            (YEAR, "2025-04-02", 3),
            (YEAR, "2025-04-03", 3),
        ]

    def test_full_set_of_each_day_matches_excel(self, tmp_path):
        """各日の全件は、その日の Excel の中身と同じ（並びは問わない）。"""
        folder = tmp_path / "2025年度"
        files = dict(
            [
                _day_file(folder, "売上_20250401.xlsx", [["A", "1"], ["B", "2"], ["C", "3"]]),
                _day_file(folder, "売上_20250402.xlsx", [["A", "1"], ["B2", "2"], ["D", "4"]]),
                _day_file(folder, "売上_20250403.xlsx", [["A", "1"], ["B2", "2"], ["D", "4"]]),
            ]
        )
        database = tmp_path / "明細.sqlite"

        _load(files, database)

        assert _days(database, "2025-04-01") == [("A", "1"), ("B", "2"), ("C", "3")]
        assert _days(database, "2025-04-02") == [("A", "1"), ("B2", "2"), ("D", "4")]
        assert _days(database, "2025-04-03") == [("A", "1"), ("B2", "2"), ("D", "4")]

    def test_same_row_twice_adds_one_row(self, tmp_path):
        """同じ行が 2 日目に 2 つあると、1 行だけ足す。"""
        folder = tmp_path / "2025年度"
        files = dict(
            [
                _day_file(folder, "売上_20250401.xlsx", [["A", "1"]]),
                _day_file(folder, "売上_20250402.xlsx", [["A", "1"], ["A", "1"]]),
            ]
        )
        database = tmp_path / "明細.sqlite"

        _load(files, database)

        rows = _read_rows(database)
        assert len(rows) == 2
        assert [(row["番号"], row["初日"], row["終了日"]) for row in rows] == [
            ("A", "2025-04-01", ""),
            ("A", "2025-04-02", ""),
        ]

    def test_row_gone_gets_end_date(self, tmp_path):
        """1 日目に 2 つあった行が 2 日目に無くなると、1 行だけ終了日が付く。"""
        folder = tmp_path / "2025年度"
        files = dict(
            [
                _day_file(folder, "売上_20250401.xlsx", [["A", "1"], ["A", "1"]]),
                _day_file(folder, "売上_20250402.xlsx", [["A", "1"]]),
            ]
        )
        database = tmp_path / "明細.sqlite"

        _load(files, database)

        rows = _read_rows(database)
        assert len(rows) == 2
        assert [(row["番号"], row["初日"], row["終了日"]) for row in rows] == [
            ("A", "2025-04-01", ""),
            ("A", "2025-04-01", "2025-04-02"),
        ]

    def test_empty_column_added_is_the_same_row(self, tmp_path):
        """2 日目にだけ空の列が増えても、同じ行は同じとみなす。"""
        folder = tmp_path / "2025年度"
        files = dict(
            [
                _day_file(folder, "売上_20250401.xlsx", [["A", "1"]]),
                _day_file(
                    folder,
                    "売上_20250402.xlsx",
                    [["A", "", "1"]],
                    ["番号", "備考", "金額"],
                ),
            ]
        )
        database = tmp_path / "明細.sqlite"

        _load(files, database)

        rows = _read_rows(database)
        assert len(rows) == 1
        assert (rows[0]["初日"], rows[0]["終了日"]) == ("2025-04-01", "")
        assert rows[0]["備考"] == ""

    def test_two_excels_of_same_date_are_combined(self, tmp_path):
        """同じ日付の Excel が 2 つなら、合わせた全行がその日の全件。"""
        folder = tmp_path / "2025年度"
        files = dict(
            [
                _day_file(folder, "東京_20250401.xlsx", [["A", "1"]]),
                _day_file(folder, "大阪_20250401.xlsx", [["B", "2"]]),
            ]
        )
        database = tmp_path / "明細.sqlite"

        _load(files, database)

        assert _days(database, "2025-04-01") == [("A", "1"), ("B", "2")]
        assert _read_records(database) == [(YEAR, "2025-04-01", 2)]

    def test_excel_without_date_stops(self, tmp_path):
        """ファイル名に日付が無い Excel があれば、名前を出して止まる。"""
        folder = tmp_path / "2025年度"
        files = dict(
            [
                _day_file(folder, "売上_20250401.xlsx", [["A", "1"]]),
                _day_file(folder, "売上.xlsx", [["B", "2"]]),
            ]
        )
        database = tmp_path / "明細.sqlite"

        with pytest.raises(ComkenError, match="日付が無い"):
            _load(files, database)

        assert not database.exists()

    def test_stops_when_detail_is_a_view(self, tmp_path):
        """前の版で作ったビュー「明細」があれば、黙って壊さずに止まる。"""
        database = tmp_path / "明細.sqlite"
        with closing(sqlite3.connect(database)) as connection:
            connection.execute('CREATE TABLE "明細_2025年度" ("年度" TEXT)')
            connection.execute('CREATE VIEW "明細" AS SELECT * FROM "明細_2025年度"')
            connection.commit()

        with pytest.raises(ComkenError, match="ビュー"):
            _load({}, database)

    def test_stops_when_record_table_is_from_old_version(self, tmp_path):
        """前の版の取込記録（元のExcel の列がある）なら、黙って壊さずに止まる。"""
        database = tmp_path / "明細.sqlite"
        with closing(sqlite3.connect(database)) as connection:
            connection.execute(
                'CREATE TABLE "明細" ("年度" TEXT, "初日" TEXT, "終了日" TEXT, '
                '"初出のExcel" TEXT, "行の指紋" TEXT)'
            )
            connection.execute(
                'CREATE TABLE "取込記録" ("年度" TEXT, "元のExcel" TEXT, '
                '"指紋" TEXT, "行数" INTEGER)'
            )
            connection.commit()

        with pytest.raises(ComkenError, match="前の版"):
            _load({}, database)

    def test_stops_when_detail_is_from_old_version(self, tmp_path):
        """前の版の明細（初日の列が無い）なら、黙って壊さずに止まる。"""
        database = tmp_path / "明細.sqlite"
        with closing(sqlite3.connect(database)) as connection:
            connection.execute(
                'CREATE TABLE "明細" ("年度" TEXT, "ファイルの日付" TEXT, "元のExcel" TEXT)'
            )
            connection.commit()

        with pytest.raises(ComkenError, match="前の版"):
            _load({}, database)

    def test_creates_index_for_year_and_first_day(self, tmp_path):
        """その年の今ある行と、作り直しの対象日を探す索引を張る。"""
        folder = tmp_path / "2025年度"
        files = dict([_day_file(folder, "売上_20250401.xlsx", [["A", "1"]])])
        database = tmp_path / "明細.sqlite"

        _load(files, database)

        indexes = _objects(database, "index")
        assert "明細_年度_終了日_行の指紋" in indexes
        assert "明細_初日" in indexes


class TestAddDays:
    def test_adding_a_day_only_adds_that_day(self, tmp_path):
        """毎日の追加では、新しい日だけ入る（前の日の行の rowid は変わらない）。"""
        folder = tmp_path / "2025年度"
        database = tmp_path / "明細.sqlite"
        files = dict(
            [
                _day_file(folder, "売上_20250401.xlsx", [["A", "1"]]),
                _day_file(folder, "売上_20250402.xlsx", [["A", "1"], ["B", "2"]]),
            ]
        )
        _load(files, database)
        before = _read_rowids(database)

        files["売上_20250403.xlsx"] = _make_excel(
            folder / "売上_20250403.xlsx", [["A", "1"], ["B", "2"], ["C", "3"]]
        )
        _load(files, database)

        rows = _read_rows(database)
        assert len(rows) == 3
        # 前の 2 行の rowid は変わらない（3 行目だけ足される）
        assert _read_rowids(database)[:2] == before
        assert rows[2]["初日"] == "2025-04-03"

    def test_running_twice_changes_nothing(self, tmp_path, caplog):
        """何も変えずに 2 回動かしても、何も変わらない。"""
        caplog.set_level(logging.INFO)
        folder = tmp_path / "2025年度"
        database = tmp_path / "明細.sqlite"
        files = dict(
            [
                _day_file(folder, "売上_20250401.xlsx", [["A", "1"]]),
                _day_file(folder, "売上_20250402.xlsx", [["A", "1"]]),
            ]
        )
        _load(files, database)
        before = _read_rowids(database)

        _load(files, database)

        assert _read_rowids(database) == before
        assert "入れた日 0 日" in caplog.text

    def test_replacing_a_day_redoes_from_that_day(self, tmp_path):
        """2 日目を差し替えると、2 日目から後ろだけ作り直す（1 日目の rowid は変わらない）。"""
        folder = tmp_path / "2025年度"
        database = tmp_path / "明細.sqlite"
        files = dict(
            [
                _day_file(folder, "売上_20250401.xlsx", [["A", "1"]]),
                _day_file(folder, "売上_20250402.xlsx", [["A", "1"], ["B", "2"]]),
            ]
        )
        _load(files, database)
        first = _read_rowids(database)[0]

        # 2 日目を差し替える（内容が変わる）
        _replace_excel(folder / "売上_20250402.xlsx", [["A", "1"], ["C", "3"]])
        _load(files, database)

        rows = _read_rows(database)
        # 1 日目の行はそのまま（rowid も変わらない）
        assert rows[0]["番号"] == "A"
        assert _read_rowids(database)[0] == first
        # 2 日目から後ろは作り直されている
        assert _days(database, "2025-04-02") == [("A", "1"), ("C", "3")]
        assert len(rows) == 2

    def test_redo_joins_a_row_that_came_back(self, tmp_path):
        """作り直しの日に戻った行は、1 行にまとめ直される。"""
        folder = tmp_path / "2025年度"
        database = tmp_path / "明細.sqlite"
        files = dict(
            [
                _day_file(folder, "売上_20250401.xlsx", [["A", "1"], ["B", "2"]]),
                _day_file(folder, "売上_20250402.xlsx", [["A", "1"]]),
                _day_file(folder, "売上_20250403.xlsx", [["A", "1"], ["B", "2"]]),
            ]
        )
        _load(files, database)
        assert [(row["番号"], row["初日"], row["終了日"]) for row in _read_rows(database)] == [
            ("A", "2025-04-01", ""),
            ("B", "2025-04-01", "2025-04-02"),
            ("B", "2025-04-03", ""),
        ]

        # 2 日目を差し替える（B が 2 日目にもいるように）
        _replace_excel(folder / "売上_20250402.xlsx", [["A", "1"], ["B", "2"]])
        _load(files, database)

        # B は 1 日目から続いてるので、1 行にまとめ直される
        assert [(row["番号"], row["初日"], row["終了日"]) for row in _read_rows(database)] == [
            ("A", "2025-04-01", ""),
            ("B", "2025-04-01", ""),
        ]

    def test_adding_a_day_in_the_middle(self, tmp_path):
        """2 日目と 3 日目の間に Excel を足すと、2 日目から作り直す。"""
        folder = tmp_path / "2025年度"
        database = tmp_path / "明細.sqlite"
        files = dict(
            [
                _day_file(folder, "売上_20250401.xlsx", [["A", "1"]]),
                _day_file(folder, "売上_20250403.xlsx", [["A", "1"], ["B", "2"]]),
            ]
        )
        _load(files, database)

        files["売上_20250402.xlsx"] = _make_excel(folder / "売上_20250402.xlsx", [["A", "1"]])
        _load(files, database)

        assert _days(database, "2025-04-01") == [("A", "1")]
        assert _days(database, "2025-04-02") == [("A", "1")]
        assert _days(database, "2025-04-03") == [("A", "1"), ("B", "2")]

    def test_deleting_a_day(self, tmp_path):
        """2 日目の Excel を消すと、2 日目から後ろを作り直す。"""
        folder = tmp_path / "2025年度"
        database = tmp_path / "明細.sqlite"
        files = dict(
            [
                _day_file(folder, "売上_20250401.xlsx", [["A", "1"]]),
                _day_file(folder, "売上_20250402.xlsx", [["A", "1"], ["B", "2"]]),
                _day_file(folder, "売上_20250403.xlsx", [["A", "1"], ["B", "2"]]),
            ]
        )
        _load(files, database)

        del files["売上_20250402.xlsx"]
        _load(files, database)

        assert _days(database, "2025-04-01") == [("A", "1")]
        assert _days(database, "2025-04-02") == [("A", "1")]
        assert _days(database, "2025-04-03") == [("A", "1"), ("B", "2")]
        assert _read_records(database) == [
            (YEAR, "2025-04-01", 1),
            (YEAR, "2025-04-03", 2),
        ]


class TestFailure:
    def test_broken_excel_keeps_previous_days(self, tmp_path):
        """読めない Excel があると、その日の前までは入ったまま止まる。"""
        folder = tmp_path / "2025年度"
        database = tmp_path / "明細.sqlite"
        files = dict(
            [
                _day_file(folder, "売上_20250401.xlsx", [["A", "1"]]),
                _day_file(folder, "売上_20250402.xlsx", [["A", "1"]]),
            ]
        )
        _load(files, database)

        # 3 日目を壊す
        (folder / "売上_20250403.xlsx").write_bytes(b"x")
        files["売上_20250403.xlsx"] = folder / "売上_20250403.xlsx"

        with pytest.raises(ComkenError, match="読めない Excel"):
            _load(files, database)

        # 2 日目までの状態のまま
        assert _read_records(database) == [(YEAR, "2025-04-01", 1), (YEAR, "2025-04-02", 1)]
        assert len(_read_rows(database)) == 1

        # 直して動かし直すと、続きから入る
        _make_excel(folder / "売上_20250403.xlsx", [["A", "1"], ["B", "2"]])
        _load(files, database)

        assert _read_records(database) == [
            (YEAR, "2025-04-01", 1),
            (YEAR, "2025-04-02", 1),
            (YEAR, "2025-04-03", 2),
        ]

    def test_row_count_mismatch_rolls_back(self, tmp_path, monkeypatch):
        """入れた行数が合わないと、ROLLBACK して止まる。"""
        folder = tmp_path / "2025年度"
        database = tmp_path / "明細.sqlite"
        files = dict([_day_file(folder, "売上_20250401.xlsx", [["A", "1"]])])
        _load(files, database)

        original = load._apply_day

        def _lose_one_row(connection, year, date, current, day_rows):
            """テスト用。入れたあと、新しく入れた行を 1 行消す（入れ損ねたのと同じ）。"""
            counts = original(connection, year, date, current, day_rows)
            connection.execute(
                "DELETE FROM 明細 WHERE rowid = (SELECT MAX(rowid) FROM 明細 WHERE 初日 = ?)",
                (date,),
            )
            return counts

        monkeypatch.setattr(load, "_apply_day", _lose_one_row)
        files["売上_20250402.xlsx"] = _make_excel(
            folder / "売上_20250402.xlsx", [["B", "2"], ["C", "3"]]
        )

        with pytest.raises(ComkenError, match="行数"):
            _load(files, database)

        # 2 日目は入っていない（1 日目だけ）
        assert _read_records(database) == [(YEAR, "2025-04-01", 1)]
        assert len(_read_rows(database)) == 1

    def test_failure_in_the_middle_keeps_earlier_days(self, tmp_path, monkeypatch):
        """3 日目の途中で落ちると、2 日目までの状態のまま。"""
        folder = tmp_path / "2025年度"
        database = tmp_path / "明細.sqlite"
        files = dict(
            [
                _day_file(folder, "売上_20250401.xlsx", [["A", "1"]]),
                _day_file(folder, "売上_20250402.xlsx", [["A", "1"]]),
            ]
        )
        _load(files, database)

        original = load._apply_day

        def _raise(connection, year, date, current, day_rows):
            """テスト用。3 日目は行を入れたあとで例外を起こす（書きかけで落ちたのと同じ）。"""
            counts = original(connection, year, date, current, day_rows)
            if date == "2025-04-03":
                raise RuntimeError("テスト用")
            return counts

        monkeypatch.setattr(load, "_apply_day", _raise)
        files["売上_20250403.xlsx"] = _make_excel(
            folder / "売上_20250403.xlsx", [["A", "1"], ["B", "2"]]
        )

        with pytest.raises(RuntimeError, match="テスト用"):
            _load(files, database)

        # 2 日目までの状態のまま
        assert _read_records(database) == [(YEAR, "2025-04-01", 1), (YEAR, "2025-04-02", 1)]

        # もう一度動かすと、3 日目が入る
        monkeypatch.undo()
        _load(files, database)

        assert _read_records(database) == [
            (YEAR, "2025-04-01", 1),
            (YEAR, "2025-04-02", 1),
            (YEAR, "2025-04-03", 2),
        ]


class TestHeader:
    def test_stops_when_header_is_blank(self, tmp_path):
        """見出しが空の列があれば、名前を出して止まる。"""
        folder = tmp_path / "2025年度"
        files = dict(
            [
                _day_file(
                    folder,
                    "売上_20250401.xlsx",
                    [["A", "", "1"]],
                    ["番号", "", "金額"],
                )
            ]
        )

        with pytest.raises(ComkenError, match="見出しが空の列"):
            _load(files, tmp_path / "明細.sqlite")

    def test_stops_when_header_uses_fixed_column_name(self, tmp_path):
        """見出しが「年度」などを使うと、表の列が重複するので止まる。"""
        folder = tmp_path / "2025年度"
        files = dict(
            [
                _day_file(
                    folder,
                    "売上_20250401.xlsx",
                    [["A", "年度", "1"]],
                    ["番号", "年度", "金額"],
                )
            ]
        )

        with pytest.raises(ComkenError, match="年度"):
            _load(files, tmp_path / "明細.sqlite")

    def test_rename_that_matches_nothing_stops(self, tmp_path):
        """付け替えの指定がどの Excel にも当たらないと、止まる。"""
        folder = tmp_path / "2025年度"
        files = dict([_day_file(folder, "売上_20250401.xlsx", [["A", "1"]])])

        with pytest.raises(ComkenError, match="どの Excel にもありません"):
            _load(files, tmp_path / "明細.sqlite", {"受付番号": "番号"})

    def test_adding_a_day_without_the_renamed_header_does_not_stop(self, tmp_path):
        """新しい日の Excel に付け替えの対象が無くても、止まらない。

        その日だけを読むと「どの Excel にもない」と誤って判断しやすいので、
        検査はプロジェクト全体を読み終えたときだけする。
        """
        folder = tmp_path / "2025年度"
        database = tmp_path / "明細.sqlite"
        files = dict([_day_file(folder, "売上_20250401.xlsx", [["A", "1"]])])
        _load(files, database, {"番号": "受付番号"})

        # 2 日目の Excel には「番号」が無い（付け替えが当たらない）
        files["売上_20250402.xlsx"] = _make_excel(
            folder / "売上_20250402.xlsx", [["B", "2"]], ["受付番号", "金額"]
        )
        _load(files, database, {"番号": "受付番号"})

        rows = _read_rows(database)
        assert [(row["受付番号"], row["初日"]) for row in rows] == [
            ("A", "2025-04-01"),
            ("B", "2025-04-02"),
        ]

    def test_rename_in_another_year_counts(self, tmp_path):
        """付け替えが別の年度にしか無くても、止まらない（全体の Excel で判定する）。"""
        older = tmp_path / "2024年度"
        newer = tmp_path / "2025年度"
        # 2024 年度の Excel には「受付番号」がある。2025 年度の Excel には「番号」がある
        older_files = dict(
            [_day_file(older, "売上_20241115.xlsx", [["A", "1"]], ["受付番号", "金額"])]
        )
        newer_files = dict([_day_file(newer, "売上_20250401.xlsx", [["B", "2"]])])
        settings = load.ReadSettings(
            sheet_name="明細",
            header_row=1,
            last_names=("金額",),
            rename_columns={"番号": "受付番号"},
        )

        load.load_years(
            {"2024年度": older_files, "2025年度": newer_files},
            settings,
            tmp_path / "明細.sqlite",
        )

        rows = _read_rows(tmp_path / "明細.sqlite")
        assert sorted(row["受付番号"] for row in rows) == ["A", "B"]

    def test_rename_changes_the_column_name(self, tmp_path):
        """付け替えは、1 ファイルずつ当てる。"""
        folder = tmp_path / "2025年度"
        files = dict([_day_file(folder, "売上_20250401.xlsx", [["A", "1"]])])
        database = tmp_path / "明細.sqlite"

        _load(files, database, {"番号": "受付番号"})

        rows = _read_rows(database)
        assert rows[0]["受付番号"] == "A"
        assert "番号" not in rows[0]
