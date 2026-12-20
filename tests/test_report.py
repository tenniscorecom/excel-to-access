"""src/report.py の集計（queries/ の .sql → 集計.xlsx）を確かめる。"""

import sqlite3
from collections.abc import Sequence
from contextlib import closing
from pathlib import Path

import pytest
from comken.exceptions import ComkenError
from openpyxl import load_workbook

from src import report


def _make_database(path: Path, rows: Sequence[tuple[str, str, str]]) -> None:
    """明細の表を 1 つだけ作る。"""
    with closing(sqlite3.connect(path)) as connection:
        connection.execute("CREATE TABLE 明細 (年度 TEXT, 支店 TEXT, 金額 TEXT)")
        connection.executemany("INSERT INTO 明細 VALUES (?, ?, ?)", rows)
        connection.commit()


def _make_queries(folder: Path, texts: dict[str, str]) -> Path:
    """queries/ フォルダに .sql を置く。"""
    folder.mkdir(parents=True, exist_ok=True)
    for name, text in texts.items():
        (folder / name).write_text(text, encoding="utf-8")
    return folder


class TestWriteReports:
    def test_writes_each_sql_to_a_sheet(self, tmp_path):
        """queries/ の .sql 1 つにつき、集計.xlsx の 1 シートになる。"""
        database = tmp_path / "明細.sqlite"
        _make_database(database, [("2025年度", "東京", "100"), ("2025年度", "大阪", "200")])
        queries = _make_queries(
            tmp_path / "queries",
            {
                "集計.sql": (
                    "SELECT 年度, 支店, SUM(CAST(金額 AS INTEGER)) AS 合計 "
                    "FROM 明細 GROUP BY 年度, 支店 ORDER BY 金額"
                )
            },
        )
        result = tmp_path / "集計.xlsx"

        report.write_reports(queries, result, database)

        workbook = load_workbook(result)
        assert workbook.sheetnames == ["集計"]
        rows = list(workbook["集計"].values)
        assert rows[0] == ("年度", "支店", "合計")
        assert rows[1:] == [("2025年度", "東京", 100), ("2025年度", "大阪", 200)]

    def test_does_not_make_result_without_sql(self, tmp_path):
        """queries/ に .sql が無いときは、集計.xlsx を作らない。"""
        database = tmp_path / "明細.sqlite"
        _make_database(database, [])
        queries = _make_queries(tmp_path / "queries", {})
        result = tmp_path / "集計.xlsx"

        report.write_reports(queries, result, database)

        assert not result.exists()

    def test_stops_when_sql_is_wrong(self, tmp_path):
        """SQL が間違っていたら、どの .sql なのかを出して止まる。"""
        database = tmp_path / "明細.sqlite"
        _make_database(database, [])
        queries = _make_queries(tmp_path / "queries", {"集計.sql": "SELECT 壊れた FROM 無いのへ"})
        result = tmp_path / "集計.xlsx"

        with pytest.raises(ComkenError, match=r"集計\.sql"):
            report.write_reports(queries, result, database)

        assert not result.exists()

    def test_stops_when_result_is_too_long(self, tmp_path, monkeypatch):
        """結果が Excel 1 シートの行数を超えると止まる。"""
        monkeypatch.setattr(report, "EXCEL_MAX_ROWS", 2)
        database = tmp_path / "明細.sqlite"
        _make_database(database, [("2025年度", "東京", "100"), ("2025年度", "大阪", "200")])
        queries = _make_queries(tmp_path / "queries", {"集計.sql": "SELECT 年度, 支店 FROM 明細"})
        result = tmp_path / "集計.xlsx"

        with pytest.raises(ComkenError, match="行を超えました"):
            report.write_reports(queries, result, database)
