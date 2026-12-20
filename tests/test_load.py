"""src/load.py の見出しの処理と、SQLite に入れる挙動を確かめる。"""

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
    """SQLite の表（またはビュー）を全部読み出す。"""
    with closing(sqlite3.connect(database_path)) as connection:
        connection.row_factory = sqlite3.Row
        rows = connection.execute(f'SELECT * FROM "{name}"').fetchall()
    return [dict(row) for row in rows]


class TestLoadYears:
    def test_renames_same_headers_from_left(self, tmp_path):
        """同じ見出しは左から順に名前を付ける。列がずれてもよく、数が違う Excel は変えない。"""
        files = {
            "a": "番号,申請,申請,備考,備考\r\n1,可,4/1,い,ろ\r\n",
            "増えた": "番号,追加,申 請,金額,申請\r\n2,x,否,5,4/2\r\n",
            "1個": "番号,申請\r\n3,4/3\r\n",
        }

        assert _load(tmp_path, files, {"申請": ["判定", "申請日"]}) == {"2025年度": 3}

        rows = _read_rows(tmp_path / "明細.sqlite", "明細_2025年度")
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

        assert _read_rows(tmp_path / "明細.sqlite", "明細_2025年度") == [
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

    def test_view_joins_every_year(self, tmp_path):
        """ビュー「明細」は全部の年度をつなぎ、ある年度に無い列は空文字になる。"""
        database = tmp_path / "明細.sqlite"
        first = {"2022年度": {"a.xlsx": _make_csv(tmp_path / "a.csv", "番号,金額\r\n1,10\r\n")}}
        second = {
            "2025年度": {"b.xlsx": _make_csv(tmp_path / "b.csv", "番号,金額,備考\r\n2,20,x\r\n")}
        }
        load.load_years(first, {}, database)
        load.load_years(second, {}, database)

        load.create_view(database)

        assert _read_rows(database, "明細") == [
            {
                "年度": "2022年度",
                "ファイルの日付": "",
                "元のExcel": "a.xlsx",
                "番号": "1",
                "金額": "10",
                "備考": "",
            },
            {
                "年度": "2025年度",
                "ファイルの日付": "",
                "元のExcel": "b.xlsx",
                "番号": "2",
                "金額": "20",
                "備考": "x",
            },
        ]
