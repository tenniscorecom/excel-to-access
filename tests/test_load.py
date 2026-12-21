"""src/load.py の見出しの処理と、SQLite に入れる挙動を確かめる。"""

import logging
import os
import sqlite3
from collections.abc import Iterator, Mapping
from contextlib import closing
from pathlib import Path

import pytest
from comken.exceptions import ComkenError

from src import load


def _make_csv(path: Path, text: str) -> Path:
    path.write_text(text, encoding="utf-8-sig", newline="")
    return path


def _csv_paths(tmp_path: Path, files: Mapping[str, str]) -> dict[str, Path]:
    """CSV を作って、年度から見た相対パス → CSV のファイルのパスを返す。"""
    paths = {}
    for name, text in sorted(files.items()):
        paths[f"{name}.xlsx"] = _make_csv(tmp_path / f"{name}.xlsx.csv", text)
    return paths


def _load(
    tmp_path: Path,
    files: Mapping[str, str],
    renames: Mapping[str, str | list[str]] | None = None,
) -> dict[str, int]:
    """CSV を作って SQLite に入れる。"""
    years: dict[str, dict[str, Path]] = {"2025年度": {}}
    for name, text in sorted(files.items()):
        path = _make_csv(tmp_path / f"{name}.xlsx.csv", text)
        years["2025年度"][f"{name}.xlsx"] = path
    return load.load_years(years, renames or {}, tmp_path / "明細.sqlite")


def _read_rows(database_path: Path, name: str) -> list[dict[str, str]]:
    """SQLite の表を全部読み出す。"""
    with closing(sqlite3.connect(database_path)) as connection:
        connection.row_factory = sqlite3.Row
        rows = connection.execute(f'SELECT * FROM "{name}"').fetchall()
    return [dict(row) for row in rows]


def _read_rowids(
    database_path: Path, name: str, year: str | None = None, excel: str | None = None
) -> list[int]:
    """SQLite の表の行の rowid を、並び順で返す。年度と Excel で絞れる。"""
    where = ""
    params: tuple[str, ...] = ()
    if year is not None and excel is not None:
        where = ' WHERE "年度" = ? AND "元のExcel" = ?'
        params = (year, excel)
    with closing(sqlite3.connect(database_path)) as connection:
        rows = connection.execute(f'SELECT rowid FROM "{name}"{where}', params).fetchall()
    return [row[0] for row in rows]


def _read_records(database_path: Path) -> list[tuple[str, str, int]]:
    """取込記録を全部読み出す（年度・元のExcel・行数）。指紋は入れない。"""
    with closing(sqlite3.connect(database_path)) as connection:
        rows = connection.execute(
            'SELECT "年度", "元のExcel", "行数" FROM "取込記録" ORDER BY "年度", "元のExcel"'
        ).fetchall()
    return [(row[0], row[1], row[2]) for row in rows]


def _objects(database_path: Path, kind: str) -> list[str]:
    """SQLite の中の表（またはビュー）の名前を、並び順で返す。"""
    with closing(sqlite3.connect(database_path)) as connection:
        rows = connection.execute(
            "SELECT name FROM sqlite_master WHERE type = ? ORDER BY name", (kind,)
        ).fetchall()
    return [row[0] for row in rows]


def _touch_later(path: Path) -> None:
    """指紋が変わるように、更新日時を先へ進める。"""
    later = path.stat().st_mtime + 10
    os.utime(path, (later, later))


class TestLoadYears:
    def test_renames_same_headers_from_left(self, tmp_path):
        """同じ見出しは左から順に名前を付ける。列がずれてもよく、数が違う Excel は変えない。"""
        files = {
            "a": "番号,申請,申請,備考,備考\r\n1,可,4/1,い,ろ\r\n",
            "増えた": "番号,追加,申 請,金額,申請\r\n2,x,否,5,4/2\r\n",
            "1個": "番号,申請\r\n3,4/3\r\n",
        }

        assert _load(tmp_path, files, {"申請": ["判定", "申請日"]}) == {"2025年度": 3}

        rows = _read_rows(tmp_path / "明細.sqlite", "明細")
        assert [{key: value for key, value in row.items() if value} for row in rows] == [
            {"年度": "2025年度", "元のExcel": "1個.xlsx", "番号": "3", "申請": "4/3"},
            {
                "年度": "2025年度",
                "元のExcel": "a.xlsx",
                "番号": "1",
                "判定": "可",
                "申請日": "4/1",
                "備考": "い",
                "備考_2": "ろ",
            },
            {
                "年度": "2025年度",
                "元のExcel": "増えた.xlsx",
                "番号": "2",
                "追加": "x",
                "判定": "否",
                "金額": "5",
                "申請日": "4/2",
            },
        ]

    def test_renames_different_headers_to_same_column(self, tmp_path):
        """言い方の違う見出しを 1 つの列にまとめる。変えた後の名前は、もう一度変えない。"""
        files = {
            "a": "備考2,備考,\r\nい,ろ,は\r\n",
            "b": "備考完了\r\nに\r\n",
        }
        renames: dict[str, str | list[str]] = {
            "備考2": "備考",
            "備考完了": "備考",
            "備考": "備考（受付）",
            "": "メモ",
        }

        _load(tmp_path, files, renames)

        assert _read_rows(tmp_path / "明細.sqlite", "明細") == [
            {
                "年度": "2025年度",
                "ファイルの日付": "",
                "元のExcel": "a.xlsx",
                "備考": "い",
                "備考（受付）": "ろ",
                "メモ": "は",
            },
            {
                "年度": "2025年度",
                "ファイルの日付": "",
                "元のExcel": "b.xlsx",
                "備考": "に",
                "備考（受付）": "",
                "メモ": "",
            },
        ]

    @pytest.mark.parametrize(
        ("renames", "message"),
        [
            ({}, "見出しが空の列があります.*\n.*C 列"),
            ({"BK": "x"}, "「BK」が、どの Excel にもありません"),
        ],
    )
    def test_wrong_column_settings_stop(self, tmp_path, renames, message):
        source = {"a": "受付日,備考,\r\n2025-04-01,x,y\r\n"}

        with pytest.raises(ComkenError, match=message):
            _load(tmp_path, source, renames)

    def test_stops_when_header_uses_fixed_column_name(self, tmp_path):
        """見出しが「年度」などを使うと、表の列が重複するので止まる。"""
        source = {"a": "年度,金額\r\n2025年度,10\r\n"}

        with pytest.raises(ComkenError, match="年度"):
            _load(tmp_path, source)

    def test_stops_when_columns_exceed_limit(self, tmp_path, monkeypatch):
        """列が SQLite の上限を超えると止まる。"""
        monkeypatch.setattr(load, "MAX_COLUMNS", 4)
        source = {"a": "番号,金額,備考\r\n1,10,x\r\n"}

        with pytest.raises(ComkenError, match="列が"):
            _load(tmp_path, source)

    def test_stops_when_merged_columns_exceed_limit(self, tmp_path, monkeypatch):
        """表の今の列と今回の列を合わせた数が上限を超えると止まる。"""
        monkeypatch.setattr(load, "MAX_COLUMNS", 5)
        database = tmp_path / "明細.sqlite"
        first = {"2022年度": {"a.xlsx": _make_csv(tmp_path / "a.csv", "番号\r\n1\r\n")}}
        load.load_years(first, {}, database)

        # 2022年度で 4 列（年度・ファイルの日付・元のExcel・番号）。2 列増えると 6 列で超える
        second = {"2025年度": {"b.xlsx": _make_csv(tmp_path / "b.csv", "金額,備考\r\n2,x\r\n")}}

        with pytest.raises(ComkenError, match="列が"):
            load.load_years(second, {}, database)

    def test_stops_when_row_count_differs(self, tmp_path, monkeypatch):
        """入れた行数が CSV の行数と違ったら止まる。"""
        source = {"a": "番号,金額\r\n1,10\r\n2,20\r\n"}

        def _drop_one_row(
            connection: sqlite3.Connection, insert_sql: str, rows: Iterator[tuple[str, ...]]
        ) -> int:
            """テスト用。1 行だけ入れない。"""
            all_rows = list(rows)
            connection.executemany(insert_sql, all_rows[:-1])
            return len(all_rows)

        monkeypatch.setattr(load, "_insert_rows", _drop_one_row)

        with pytest.raises(ComkenError, match="行数"):
            _load(tmp_path, source)

    def test_stops_when_detail_is_a_view(self, tmp_path):
        """前の版で作ったビュー「明細」があれば、黙って壊さずに止まる。"""
        database = tmp_path / "明細.sqlite"
        with closing(sqlite3.connect(database)) as connection:
            connection.execute('CREATE TABLE "明細_2025年度" ("年度" TEXT)')
            connection.execute('CREATE VIEW "明細" AS SELECT * FROM "明細_2025年度"')
            connection.commit()

        with pytest.raises(ComkenError, match="ビュー"):
            _load(tmp_path, {"a": "番号\r\n1\r\n"})

    def test_stops_when_record_table_is_from_old_version(self, tmp_path):
        """前の版（年度ごとの記録）の取込記録なら、黙って壊さずに止まる。"""
        database = tmp_path / "明細.sqlite"
        with closing(sqlite3.connect(database)) as connection:
            connection.execute(
                'CREATE TABLE "明細" ("年度" TEXT, "ファイルの日付" TEXT, "元のExcel" TEXT)'
            )
            connection.execute(
                'CREATE TABLE "取込記録" ("年度" TEXT PRIMARY KEY, "指紋" TEXT, "行数" INTEGER)'
            )
            connection.commit()

        with pytest.raises(ComkenError, match="前の版"):
            load.load_years(
                {"2025年度": _csv_paths(tmp_path, {"a": "番号\r\n1\r\n"})}, {}, database
            )

    def test_two_years_go_into_one_table(self, tmp_path):
        """2 年度とも表「明細」に入り、年度ごとの表もビューも作られない。"""
        database = tmp_path / "明細.sqlite"
        first = {"2022年度": {"a.xlsx": _make_csv(tmp_path / "a.csv", "番号,金額\r\n1,10\r\n")}}
        second = {"2025年度": {"b.xlsx": _make_csv(tmp_path / "b.csv", "番号,金額\r\n2,20\r\n")}}

        load.load_years(first, {}, database)
        load.load_years(second, {}, database)

        assert set(_objects(database, "table")) == {"明細", "取込記録"}
        assert _objects(database, "view") == []
        # 年度と Excel を探す・消すときに全行を読まずに済むように、複合索引を張る
        assert "明細_年度_元のExcel" in _objects(database, "index")
        assert "明細_年度" not in _objects(database, "index")
        rows = _read_rows(database, "明細")
        assert [(row["年度"], row["元のExcel"], row["番号"]) for row in rows] == [
            ("2022年度", "a.xlsx", "1"),
            ("2025年度", "b.xlsx", "2"),
        ]

    def test_columns_of_each_year_are_filled_with_empty_text(self, tmp_path):
        """後の年度にしかない列は前の年度の行で空文字、逆も空文字になる。"""
        database = tmp_path / "明細.sqlite"
        first = {"2022年度": {"a.xlsx": _make_csv(tmp_path / "a.csv", "番号,古い列\r\n1,x\r\n")}}
        second = {"2025年度": {"b.xlsx": _make_csv(tmp_path / "b.csv", "番号,新しい列\r\n2,y\r\n")}}

        load.load_years(first, {}, database)
        load.load_years(second, {}, database)

        assert _read_rows(database, "明細") == [
            {
                "年度": "2022年度",
                "ファイルの日付": "",
                "元のExcel": "a.xlsx",
                "番号": "1",
                "古い列": "x",
                "新しい列": "",
            },
            {
                "年度": "2025年度",
                "ファイルの日付": "",
                "元のExcel": "b.xlsx",
                "番号": "2",
                "古い列": "",
                "新しい列": "y",
            },
        ]

    def test_loading_same_year_again_replaces_its_rows(self, tmp_path):
        """同じ年度を入れ直しても二重にならず、ほかの年度の行は残る。"""
        database = tmp_path / "明細.sqlite"
        csv_path = _make_csv(tmp_path / "a.csv", "番号\r\n1\r\n")
        load.load_years({"2022年度": {"a.xlsx": csv_path}}, {}, database)
        load.load_years(
            {"2025年度": {"b.xlsx": _make_csv(tmp_path / "b.csv", "番号\r\n9\r\n")}}, {}, database
        )

        # 2022年度の CSV を差し替える（更新日時も変えて指紋を変える）
        _make_csv(csv_path, "番号\r\n2\r\n")
        _touch_later(csv_path)
        load.load_years({"2022年度": {"a.xlsx": csv_path}}, {}, database)

        rows = _read_rows(database, "明細")
        assert [(row["年度"], row["番号"]) for row in rows] == [
            ("2025年度", "9"),
            ("2022年度", "2"),
        ]

    def test_keeps_previous_rows_when_insert_fails(self, tmp_path, monkeypatch):
        """入れ直しの途中で落ちると、その年度の前の行は前のまま残る。"""
        database = tmp_path / "明細.sqlite"
        csv_path = _make_csv(tmp_path / "a.csv", "番号\r\n1\r\n")
        load.load_years({"2025年度": {"a.xlsx": csv_path}}, {}, database)

        def _raise(
            connection: sqlite3.Connection, insert_sql: str, rows: Iterator[tuple[str, ...]]
        ) -> int:
            """テスト用。1 行だけ入れたところで例外を起こす。"""
            iterator = iter(rows)
            connection.executemany(insert_sql, [next(iterator)])
            raise RuntimeError("テスト用")

        monkeypatch.setattr(load, "_insert_rows", _raise)
        _make_csv(csv_path, "番号\r\n2\r\n")
        _touch_later(csv_path)

        with pytest.raises(RuntimeError, match="テスト用"):
            load.load_years({"2025年度": {"a.xlsx": csv_path}}, {}, database)

        rows = _read_rows(database, "明細")
        assert [(row["年度"], row["番号"]) for row in rows] == [("2025年度", "1")]

    def test_same_fingerprint_skips_loading(self, tmp_path, caplog):
        """指紋が同じなら入れ直さない。RENAME_COLUMNS を変えると入れ直す。"""
        caplog.set_level(logging.INFO)
        database = tmp_path / "明細.sqlite"
        paths = _csv_paths(tmp_path, {"a": "番号,金額\r\n1,10\r\n"})
        load.load_years({"2025年度": paths}, {}, database)
        before = _read_rowids(database, "明細")

        load.load_years({"2025年度": paths}, {}, database)

        assert "変わらず 1 件" in caplog.text
        # 入れ直さなかったときの目印も残る（行も消えない）
        assert _read_rowids(database, "明細") == before

        # 見出しが変わると指紋も変わるので、入れ直す
        load.load_years({"2025年度": paths}, {"番号": "受付番号"}, database)

        rows = _read_rows(database, "明細")
        assert [row["元のExcel"] for row in rows] == ["a.xlsx"]
        assert "受付番号" in rows[0]


class TestLoadOneFileAtATime:
    """Excel 1 ファイルごとに直しの動き。"""

    def test_added_file_only_adds_its_rows(self, tmp_path):
        """1 ファイルを足すと、そのファイルの行だけが増えて、ほかの行は消えない。"""
        database = tmp_path / "明細.sqlite"
        paths = _csv_paths(tmp_path, {"a": "番号\r\n1\r\n"})
        load.load_years({"2025年度": paths}, {}, database)
        before = _read_rowids(database, "明細", "2025年度", "a.xlsx")

        # a の CSV は書き直さず（指紋が変わらないように）、b だけ足す
        paths["b.xlsx"] = _make_csv(tmp_path / "b.xlsx.csv", "番号\r\n2\r\n")
        load.load_years({"2025年度": paths}, {}, database)

        rows = _read_rows(database, "明細")
        assert [(row["元のExcel"], row["番号"]) for row in rows] == [
            ("a.xlsx", "1"),
            ("b.xlsx", "2"),
        ]
        # ほかのファイルの行は DELETE されていない（rowid も同じまま）
        assert _read_rowids(database, "明細", "2025年度", "a.xlsx") == before
        assert _read_records(database) == [
            ("2025年度", "a.xlsx", 1),
            ("2025年度", "b.xlsx", 1),
        ]

    def test_replaced_excel_updates_only_its_rows(self, tmp_path):
        """Excel を差し替えると、そのファイルの行だけ新しい値になる。"""
        database = tmp_path / "明細.sqlite"
        paths = _csv_paths(tmp_path, {"a": "番号\r\n1\r\n", "b": "番号\r\n2\r\n"})
        load.load_years({"2025年度": paths}, {}, database)
        before_b = _read_rowids(database, "明細", "2025年度", "b.xlsx")

        # a を差し替える
        _make_csv(paths["a.xlsx"], "番号\r\n9\r\n")
        _touch_later(paths["a.xlsx"])
        load.load_years({"2025年度": paths}, {}, database)

        rows = _read_rows(database, "明細")
        assert [(row["元のExcel"], row["番号"]) for row in rows] == [
            ("b.xlsx", "2"),
            ("a.xlsx", "9"),
        ]
        # b は入れ直していない
        assert _read_rowids(database, "明細", "2025年度", "b.xlsx") == before_b

    def test_deleted_excel_removes_its_rows_and_record(self, tmp_path):
        """フォルダから Excel を消すと、そのファイルの行と記録が消える。"""
        database = tmp_path / "明細.sqlite"
        paths = _csv_paths(tmp_path, {"a": "番号\r\n1\r\n", "b": "番号\r\n2\r\n"})
        load.load_years({"2025年度": paths}, {}, database)

        # a をフォルダから消す
        del paths["a.xlsx"]
        load.load_years({"2025年度": paths}, {}, database)

        rows = _read_rows(database, "明細")
        assert [(row["元のExcel"], row["番号"]) for row in rows] == [("b.xlsx", "2")]
        assert _read_records(database) == [("2025年度", "b.xlsx", 1)]

    def test_running_twice_changes_nothing(self, tmp_path):
        """何も変えずに 2 回動かしても、何も入れ直さない。"""
        database = tmp_path / "明細.sqlite"
        paths = _csv_paths(tmp_path, {"a": "番号\r\n1\r\n", "b": "番号\r\n2\r\n"})
        load.load_years({"2025年度": paths}, {}, database)
        before = _read_rowids(database, "明細")

        load.load_years({"2025年度": paths}, {}, database)

        assert _read_rowids(database, "明細") == before
        assert _read_records(database) == [
            ("2025年度", "a.xlsx", 1),
            ("2025年度", "b.xlsx", 1),
        ]

    def test_failure_in_second_file_keeps_first_file(self, tmp_path, monkeypatch):
        """2 つ目のファイルの途中で落ちると、1 つ目は入ったまま、2 つ目は前の中身のまま。"""
        database = tmp_path / "明細.sqlite"
        paths = _csv_paths(tmp_path, {"a": "番号\r\n1\r\n", "b": "番号\r\n2\r\n"})
        load.load_years({"2025年度": paths}, {}, database)

        # a と b を両方差し替える
        _make_csv(paths["a.xlsx"], "番号\r\n9\r\n")
        _touch_later(paths["a.xlsx"])
        _make_csv(paths["b.xlsx"], "番号\r\n3\r\n")
        _touch_later(paths["b.xlsx"])

        original = load._insert_rows
        calls: list[int] = []

        def _raise_on_second(
            connection: sqlite3.Connection, insert_sql: str, rows: Iterator[tuple[str, ...]]
        ) -> int:
            """テスト用。2 つ目のファイルの入れ直しで例外を起こす。"""
            calls.append(1)
            if len(calls) == 2:
                raise RuntimeError("テスト用")
            return original(connection, insert_sql, rows)

        monkeypatch.setattr(load, "_insert_rows", _raise_on_second)

        with pytest.raises(RuntimeError, match="テスト用"):
            load.load_years({"2025年度": paths}, {}, database)

        # 1 つ目（a）は新しい値が入ったまま、2 つ目（b）は前の中身のまま
        rows = _read_rows(database, "明細")
        assert [(row["元のExcel"], row["番号"]) for row in rows] == [
            ("b.xlsx", "2"),
            ("a.xlsx", "9"),
        ]
        # b の記録も前のまま（指紋と行数）
        assert _read_records(database) == [
            ("2025年度", "a.xlsx", 1),
            ("2025年度", "b.xlsx", 1),
        ]

        # もう一度動かすと、2 つ目だけ入る
        monkeypatch.setattr(load, "_insert_rows", original)
        load.load_years({"2025年度": paths}, {}, database)

        rows = _read_rows(database, "明細")
        assert [(row["元のExcel"], row["番号"]) for row in rows] == [
            ("a.xlsx", "9"),
            ("b.xlsx", "3"),
        ]

    def test_row_count_differs_keeps_previous_rows(self, tmp_path, monkeypatch):
        """行数が合わないと止まり、そのファイルは前の中身のまま。"""
        database = tmp_path / "明細.sqlite"
        paths = _csv_paths(tmp_path, {"a": "番号\r\n1\r\n"})
        load.load_years({"2025年度": paths}, {}, database)

        _make_csv(paths["a.xlsx"], "番号\r\n2\r\n")
        _touch_later(paths["a.xlsx"])

        def _drop_one_row(
            connection: sqlite3.Connection, insert_sql: str, rows: Iterator[tuple[str, ...]]
        ) -> int:
            """テスト用。1 行だけ入れない。"""
            all_rows = list(rows)
            connection.executemany(insert_sql, all_rows[:-1])
            return len(all_rows)

        monkeypatch.setattr(load, "_insert_rows", _drop_one_row)

        with pytest.raises(ComkenError, match="行数"):
            load.load_years({"2025年度": paths}, {}, database)

        rows = _read_rows(database, "明細")
        assert [(row["元のExcel"], row["番号"]) for row in rows] == [("a.xlsx", "1")]
        # 記録も前のまま
        assert _read_records(database) == [("2025年度", "a.xlsx", 1)]

    def test_new_column_is_empty_for_other_files(self, tmp_path):
        """新しいファイルにしかない列は、前のファイルの行では空文字。"""
        database = tmp_path / "明細.sqlite"
        paths = _csv_paths(tmp_path, {"a": "番号,金額\r\n1,10\r\n", "b": "番号,備考\r\n2,x\r\n"})
        load.load_years({"2025年度": paths}, {}, database)

        rows = _read_rows(database, "明細")
        assert [(row["元のExcel"], row["金額"], row["備考"]) for row in rows] == [
            ("a.xlsx", "10", ""),
            ("b.xlsx", "", "x"),
        ]

    def test_rename_reloads_only_the_file_whose_header_changed(self, tmp_path):
        """RENAME_COLUMNS を変えると、見出しが変わるファイルだけ入れ直す。"""
        database = tmp_path / "明細.sqlite"
        paths = _csv_paths(tmp_path, {"a": "番号,金額\r\n1,10\r\n", "b": "番号,備考\r\n2,x\r\n"})
        load.load_years({"2025年度": paths}, {}, database)
        before_b = _read_rowids(database, "明細", "2025年度", "b.xlsx")

        # 「金額」の見出しを持つ a だけが変わるように付け替える
        load.load_years({"2025年度": paths}, {"金額": "金額（税込）"}, database)

        rows = _read_rows(database, "明細")
        # 入れ直した a の行は後ろへ移る（b は入れ直していないので前のまま）
        assert [(row["元のExcel"], row["金額"], row["金額（税込）"]) for row in rows] == [
            ("b.xlsx", "", ""),
            ("a.xlsx", "", "10"),
        ]
        # b は入れ直していない（rowid が変わらない）
        assert _read_rowids(database, "明細", "2025年度", "b.xlsx") == before_b
