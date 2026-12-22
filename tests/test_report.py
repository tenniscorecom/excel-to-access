"""src/report.py の対象日ごとの集計を確かめる。

本物の SQLite と本物の Excel（集計の書き出し）を使う。
"""

import logging
import sqlite3
from contextlib import closing
from pathlib import Path

import pytest
from comken.exceptions import ComkenError
from openpyxl import load_workbook

from src import report

# 明細の行（年度・初日・終了日・初出のExcel・行の指紋・番号・金額）
A_ROW = ("2025年度", "2025-04-01", "", "売上_20250401.xlsx", "a", "A", "100")
B_ROW = ("2025年度", "2025-04-01", "2025-04-02", "売上_20250401.xlsx", "b", "B", "200")
C_ROW = ("2025年度", "2025-04-02", "", "売上_20250402.xlsx", "c", "C", "300")
# 去年の年度（2024年度）の行
OLD_ROW = ("2024年度", "2024-11-15", "", "売上_20241115.xlsx", "d", "X", "50")
RECORDS = [
    ("2025年度", "2025-04-01", "f1", 2),
    ("2025年度", "2025-04-02", "f2", 2),
    ("2024年度", "2024-11-15", "f3", 1),
]


def _make_database(path: Path) -> Path:
    """明細と取込記録の表を、直接作る。"""
    with closing(sqlite3.connect(path)) as connection:
        connection.execute(
            'CREATE TABLE "明細" ("年度" TEXT, "初日" TEXT, "終了日" TEXT, '
            '"初出のExcel" TEXT, "行の指紋" TEXT, "番号" TEXT, "金額" TEXT)'
        )
        connection.executemany(
            'INSERT INTO "明細" VALUES (?, ?, ?, ?, ?, ?, ?)', [A_ROW, B_ROW, C_ROW, OLD_ROW]
        )
        connection.execute(
            'CREATE TABLE "取込記録" ("年度" TEXT, "日付" TEXT, "指紋" TEXT, "行数" INTEGER, '
            'PRIMARY KEY ("年度", "日付"))'
        )
        connection.executemany('INSERT INTO "取込記録" VALUES (?, ?, ?, ?)', RECORDS)
        connection.commit()
    return path


def _make_queries(folder: Path, texts: dict[str, str]) -> Path:
    """queries/ フォルダに .sql を置く。"""
    folder.mkdir(parents=True, exist_ok=True)
    for name, text in texts.items():
        (folder / name).write_text(text, encoding="utf-8")
    return folder


def _make_tables(folder: Path, texts: dict[str, str]) -> Path:
    """tables/ フォルダに .sql を置く。"""
    folder.mkdir(parents=True, exist_ok=True)
    for name, text in texts.items():
        (folder / name).write_text(text, encoding="utf-8")
    return folder


def _write(
    tmp_path: Path,
    target_dates: str | list[str],
    queries: dict[str, str] | None = None,
    tables: dict[str, str] | None = None,
) -> Path:
    """集計を 1 回作って、集計.xlsx のパスを返す。"""
    database = _make_database(tmp_path / "明細.sqlite")
    query_folder = _make_queries(tmp_path / "queries", queries or {"集計.sql": "SELECT 1 AS 番号"})
    table_folder = _make_tables(tmp_path / "tables", tables or {})
    result = tmp_path / "集計.xlsx"
    report.write_reports(query_folder, table_folder, result, database, target_dates)
    return result


def _values(result: Path, sheet_name: str) -> list[tuple[object, ...]]:
    """集計の Excel の 1 シートを読み出す。"""
    workbook = load_workbook(result)
    return list(workbook[sheet_name].values)


class TestTargetDates:
    def test_uses_the_day_before_when_no_excel(self, tmp_path):
        """休みの日（Excel が無い日）を対象日にすると、前の日の全件を使う。"""
        result = _write(
            tmp_path,
            ["2025-04-05"],
            {"集計.sql": "SELECT 番号 FROM 対象日の明細 ORDER BY 番号"},
        )

        rows = _values(result, "集計")
        assert rows[0] == ("対象日", "基準日", "番号")
        assert rows[1:] == [("2025-04-05", "2025-04-02", "A"), ("2025-04-05", "2025-04-02", "C")]

    def test_uses_the_day_itself_when_there_is_excel(self, tmp_path):
        """Excel がある日を対象日にすると、その日の全件を使う。"""
        result = _write(
            tmp_path,
            ["2025-04-02"],
            {"集計.sql": "SELECT 番号 FROM 対象日の明細 ORDER BY 番号"},
        )

        rows = _values(result, "集計")
        assert rows[1:] == [("2025-04-02", "2025-04-02", "A"), ("2025-04-02", "2025-04-02", "C")]

    def test_two_years_in_one_run(self, tmp_path):
        """去年の年度と今年の年度の対象日を 1 回で出せる。"""
        result = _write(
            tmp_path,
            ["2025-04-02", "2024-11-15"],
            {"集計.sql": "SELECT 番号 FROM 対象日の明細 ORDER BY 番号"},
        )

        rows = _values(result, "集計")
        assert rows[1:] == [
            ("2025-04-02", "2025-04-02", "A"),
            ("2025-04-02", "2025-04-02", "C"),
            ("2024-11-15", "2024-11-15", "X"),
        ]

    def test_skips_target_date_before_data(self, tmp_path, caplog):
        """対象日より前に 1 日も無いときは、警告して取り上げる。"""
        caplog.set_level(logging.WARNING)

        result = _write(tmp_path, ["2020-01-01"], {"集計.sql": "SELECT 番号 FROM 対象日の明細"})

        assert "1 日も入っていません" in caplog.text
        assert not result.exists()

    def test_empty_target_dates_uses_newest_day(self, tmp_path):
        """対象日の指定が無いときは、入っている一番新しい日を使う。"""
        result = _write(tmp_path, "", {"集計.sql": "SELECT 番号 FROM 対象日の明細"})

        rows = _values(result, "集計")
        assert rows[1] == ("2025-04-02", "2025-04-02", "A")

    def test_wrong_date_format_stops(self, tmp_path):
        """日付の書き方が違うと、対処つきのエラーで止まる。"""
        with pytest.raises(ComkenError, match="YYYY-MM-DD"):
            _write(tmp_path, ["2025/04/02"], {"集計.sql": "SELECT 番号 FROM 対象日の明細"})

    def test_stops_when_there_is_no_day_at_all(self, tmp_path):
        """明細が 1 日も入っていないときは、止まる。"""
        database = tmp_path / "明細.sqlite"
        with closing(sqlite3.connect(database)) as connection:
            connection.execute('CREATE TABLE "明細" ("年度" TEXT, "初日" TEXT, "終了日" TEXT)')
            connection.execute('CREATE TABLE "取込記録" ("年度" TEXT, "日付" TEXT)')
            connection.commit()
        query_folder = _make_queries(tmp_path / "queries", {"集計.sql": "SELECT 1 AS 番号"})

        with pytest.raises(ComkenError, match="1 日も入っていません"):
            report.write_reports(
                query_folder, tmp_path / "tables", tmp_path / "集計.xlsx", database, ""
            )


class TestTables:
    def test_queries_read_the_table_of_tables(self, tmp_path):
        """tables/ で作った表を、queries/ から読める。"""
        result = _write(
            tmp_path,
            ["2025-04-02"],
            {"集計.sql": 'SELECT 判定, 件数 FROM "02_b" ORDER BY 判定'},
            {
                "01_a.sql": (
                    "SELECT *, CASE WHEN CAST(金額 AS INTEGER) >= 200 THEN '大きい' "
                    "ELSE '小さい' END AS 判定 FROM 対象日の明細"
                ),
                "02_b.sql": 'SELECT 判定, COUNT(*) AS 件数 FROM "01_a" GROUP BY 判定',
            },
        )

        rows = _values(result, "集計")
        assert rows[0] == ("対象日", "基準日", "判定", "件数")
        assert rows[1:] == [
            ("2025-04-02", "2025-04-02", "大きい", 1),
            ("2025-04-02", "2025-04-02", "小さい", 1),
        ]

    def test_stops_when_table_name_is_detail(self, tmp_path):
        """tables/ の表の名前が「明細」は、本物の表とぶつかるので止まる。"""
        database = _make_database(tmp_path / "明細.sqlite")
        query_folder = _make_queries(tmp_path / "queries", {"集計.sql": "SELECT 1 AS 番号"})
        table_folder = _make_tables(tmp_path / "tables", {"明細.sql": "SELECT 1 AS 番号"})

        with pytest.raises(ComkenError, match="使えません"):
            report.write_reports(
                query_folder, table_folder, tmp_path / "集計.xlsx", database, ["2025-04-02"]
            )

    def test_name_that_only_starts_with_detail_is_allowed(self, tmp_path):
        """「明細_判定」のように、本物の表と名前が違えば作れる。"""
        database = _make_database(tmp_path / "明細.sqlite")
        query_folder = _make_queries(
            tmp_path / "queries", {"集計.sql": "SELECT 番号 FROM 明細_判定 ORDER BY 番号"}
        )
        table_folder = _make_tables(
            tmp_path / "tables", {"明細_判定.sql": "SELECT 番号 FROM 対象日の明細"}
        )
        result = tmp_path / "集計.xlsx"

        report.write_reports(query_folder, table_folder, result, database, ["2025-04-02"])

        assert [row[-1] for row in _values(result, "集計")[1:]] == ["A", "C"]

    def test_stops_when_table_sql_is_wrong(self, tmp_path):
        """tables/ の SQL が間違っていたら、どの .sql なのかを出して止まる。"""
        database = _make_database(tmp_path / "明細.sqlite")
        query_folder = _make_queries(tmp_path / "queries", {"集計.sql": "SELECT 1 AS 番号"})
        table_folder = _make_tables(
            tmp_path / "tables", {"01_判定.sql": "SELECT 壊れた FROM 無いのへ"}
        )

        with pytest.raises(ComkenError, match=r"01_判定\.sql"):
            report.write_reports(
                query_folder, table_folder, tmp_path / "集計.xlsx", database, ["2025-04-02"]
            )

    def test_example_files_are_not_run(self, tmp_path):
        """見本（.sql.例）は実行されない。"""
        database = _make_database(tmp_path / "明細.sqlite")
        broken = "SELECT 壊れた FROM 無いのへ"
        query_folder = _make_queries(tmp_path / "queries", {"集計.sql.例": broken})
        table_folder = _make_tables(tmp_path / "tables", {"01_判定.sql.例": broken})
        result = tmp_path / "集計.xlsx"

        report.write_reports(query_folder, table_folder, result, database, ["2025-04-02"])

        assert not result.exists()


class TestQueries:
    def test_query_of_detail_runs_once(self, tmp_path):
        """明細そのものを見る SQL は、1 回だけ実行する。"""
        result = _write(
            tmp_path,
            ["2025-04-02", "2024-11-15"],
            {
                "明細.sql": (
                    'SELECT "初日", COUNT(*) AS 件数 FROM 明細 GROUP BY "初日" ORDER BY "初日"'
                )
            },
        )

        rows = _values(result, "明細")
        assert rows == [
            ("初日", "件数"),
            ("2024-11-15", 1),
            ("2025-04-01", 2),
            ("2025-04-02", 1),
        ]

    def test_rows_are_stacked_for_each_target_date(self, tmp_path):
        """対象日ごとの SQL の結果は、1 シートに縦に積む（見出しは 1 回だけ）。"""
        result = _write(
            tmp_path,
            ["2025-04-02", "2024-11-15"],
            {"集計.sql": "SELECT 番号 FROM 対象日の明細 ORDER BY 番号"},
        )

        rows = _values(result, "集計")
        assert rows[0] == ("対象日", "基準日", "番号")
        assert rows[1:] == [
            ("2025-04-02", "2025-04-02", "A"),
            ("2025-04-02", "2025-04-02", "C"),
            ("2024-11-15", "2024-11-15", "X"),
        ]

    def test_target_date_is_not_doubled_when_selected(self, tmp_path):
        """SQL が「対象日」を選んでいれば、先頭に二重に足さない（見本の集計の形）。"""
        result = _write(
            tmp_path,
            ["2025-04-02"],
            {"集計.sql": "SELECT 対象日, COUNT(*) AS 件数 FROM 対象日の明細 GROUP BY 対象日"},
        )

        assert _values(result, "集計") == [
            ("基準日", "対象日", "件数"),
            ("2025-04-02", "2025-04-02", 2),
        ]

    def test_excel_column_named_base_date_does_not_change_rows(self, tmp_path):
        """Excel に「基準日」という列があっても、対象日の全件はその列に左右されない。"""
        database = _make_database(tmp_path / "明細.sqlite")
        with closing(sqlite3.connect(database)) as connection:
            connection.execute('ALTER TABLE "明細" ADD COLUMN "基準日" TEXT DEFAULT \'0000-00-00\'')
            connection.commit()
        query_folder = _make_queries(
            tmp_path / "queries", {"集計.sql": "SELECT 番号 FROM 対象日の明細 ORDER BY 番号"}
        )
        result = tmp_path / "集計.xlsx"

        report.write_reports(query_folder, tmp_path / "tables", result, database, ["2025-04-02"])

        assert [row[-1] for row in _values(result, "集計")[1:]] == ["A", "C"]

    def test_does_not_make_result_without_sql(self, tmp_path):
        """queries/ に .sql が無いときは、集計.xlsx を作らない。"""
        database = _make_database(tmp_path / "明細.sqlite")
        query_folder = _make_queries(tmp_path / "queries", {})
        result = tmp_path / "集計.xlsx"

        report.write_reports(query_folder, tmp_path / "tables", result, database, ["2025-04-02"])

        assert not result.exists()

    def test_stops_when_sql_is_wrong(self, tmp_path):
        """SQL が間違っていたら、どの .sql なのかを出して止まる。"""
        database = _make_database(tmp_path / "明細.sqlite")
        query_folder = _make_queries(
            tmp_path / "queries", {"集計.sql": "SELECT 壊れた FROM 無いのへ"}
        )
        result = tmp_path / "集計.xlsx"

        with pytest.raises(ComkenError, match=r"集計\.sql"):
            report.write_reports(
                query_folder, tmp_path / "tables", result, database, ["2025-04-02"]
            )

        assert not result.exists()

    def test_stops_when_result_is_too_long(self, tmp_path, monkeypatch):
        """結果が Excel 1 シートの行数を超えると止まる。"""
        monkeypatch.setattr(report, "EXCEL_MAX_ROWS", 2)
        database = _make_database(tmp_path / "明細.sqlite")
        query_folder = _make_queries(tmp_path / "queries", {"集計.sql": "SELECT 番号 FROM 明細"})
        result = tmp_path / "集計.xlsx"

        with pytest.raises(ComkenError, match="行を超えました"):
            report.write_reports(
                query_folder, tmp_path / "tables", result, database, ["2025-04-02"]
            )


class TestReviewFixes:
    def test_column_name_containing_table_name_is_not_per_date(self):
        """「判定」の表があっても、列の「判定結果」・コメント・文字では対象日ごとにしない。"""
        sql = "SELECT 判定結果, '判定' AS 種類 FROM 明細 -- 対象日の明細 は使わない"
        assert report._uses_target_date(sql, ["判定"]) is False
        assert report._uses_target_date("SELECT * FROM 判定", ["判定"]) is True
        assert report._uses_target_date('SELECT * FROM "対象日の明細"', []) is True

    def test_same_target_date_twice_is_written_once(self):
        assert report._parse_target_dates(["2025-04-02", "2025-04-02"]) == ["2025-04-02"]

    def test_old_database_stops_with_guidance(self, tmp_path):
        """前の版の SQLite は、集計でも素の sqlite3 のエラーでなく、消す案内で止まる。"""
        database = tmp_path / "明細.sqlite"
        with closing(sqlite3.connect(database)) as connection:
            connection.execute('CREATE TABLE "取込記録" ("年度" TEXT, "ファイル" TEXT)')
            connection.commit()
        query_folder = _make_queries(tmp_path / "queries", {"集計.sql": "SELECT 1 AS 番号"})

        with pytest.raises(ComkenError, match="前の版の形"):
            report.write_reports(
                query_folder, tmp_path / "tables", tmp_path / "集計.xlsx", database, ""
            )
