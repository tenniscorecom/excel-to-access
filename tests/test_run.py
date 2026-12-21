"""年度の Excel → CSV → SQLite → 集計 の流れを、本物の Excel と本物の SQLite で確かめる。"""

import datetime
import logging
import os
import sqlite3
from contextlib import closing
from pathlib import Path

import pytest
from comken import Config
from comken.exceptions import ComkenError, ConfigKeyNotFoundError
from comken.runtime import dry_run
from openpyxl import Workbook, load_workbook

import main as main_module
from src import run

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


def _make_query(folder: Path) -> None:
    """集計の SQL を 1 つ置く。"""
    queries = folder / "queries"
    queries.mkdir(parents=True, exist_ok=True)
    (queries / "集計.sql").write_text(
        "SELECT 年度, SUM(CAST(金額 AS INTEGER)) AS 合計 FROM 明細 GROUP BY 年度",
        encoding="utf-8",
    )


def _read_rows(database_path: Path, name: str) -> list[dict[str, str]]:
    """SQLite の表を全部読み出す。"""
    with closing(sqlite3.connect(database_path)) as connection:
        connection.row_factory = sqlite3.Row
        rows = connection.execute(f'SELECT * FROM "{name}"').fetchall()
    return [dict(row) for row in rows]


def _read_rowids(database_path: Path, name: str) -> list[int]:
    """SQLite の表の行の rowid を、並び順で返す。"""
    with closing(sqlite3.connect(database_path)) as connection:
        rows = connection.execute(f'SELECT rowid FROM "{name}"').fetchall()
    return [row[0] for row in rows]


def _set_input(monkeypatch: pytest.MonkeyPatch, project: Path, folder: Path) -> None:
    """Config は同じパスを読み直さないので、呼び出しごとに別のファイルに書く。"""
    text = (project / "config.ini").read_text(encoding="utf-8")
    text = text.replace("./input/2025年度", str(folder))
    name = "入力" + str(folder).replace("\\", "_").replace(":", "_") + ".ini"
    path = project / name
    path.write_text(text, encoding="utf-8")
    monkeypatch.setattr(run, "config", Config(path))


def _set_paths(monkeypatch: pytest.MonkeyPatch, folder: Path) -> None:
    """指定のフォルダ読み書きの config.ini を作って、run.config を差し替える。"""
    path = folder / "config.ini"
    path.write_text(
        "[FILES]\n"
        f"INPUT_FOLDER = {folder / 'input/2025年度'}\n"
        f"OUTPUT_FOLDER = {folder / 'output'}\n"
        f"DATABASE_PATH = {folder / 'output/明細.sqlite'}\n"
        f"QUERY_FOLDER = {folder / 'queries'}\n"
        f"RESULT_PATH = {folder / 'output/集計.xlsx'}\n",
        encoding="utf-8",
    )
    monkeypatch.setattr(run, "config", Config(path))


def _record_steps(monkeypatch: pytest.MonkeyPatch) -> list[str]:
    """工程の関数を「呼ばれた名を記録するだけ」に差し替える。返すのは記録の入れ物。"""
    called: list[str] = []

    def record(name: str) -> None:
        called.append(name)

    for name in ("csv", "load", "report"):
        monkeypatch.setitem(run.STEPS, name, lambda name=name: record(name))
    return called


@pytest.fixture
def project(tmp_path, monkeypatch):
    (tmp_path / "config.ini").write_text(
        "[FILES]\n"
        "INPUT_FOLDER = ./input/2025年度\n"
        "OUTPUT_FOLDER = ./output\n"
        "DATABASE_PATH = ./output/明細.sqlite\n"
        "QUERY_FOLDER = ./queries\n"
        "RESULT_PATH = ./output/集計.xlsx\n",
        encoding="utf-8",
    )
    monkeypatch.setattr(run, "LAST_COLUMN_NAMES", ["金額", "金額（税込）"])
    monkeypatch.setattr(run, "RENAME_COLUMNS", {"番号": "受付番号"})
    monkeypatch.setattr(run, "config", Config(tmp_path / "config.ini"))
    return tmp_path


class TestRun:
    def test_loads_excels_of_subfolders_into_detail_table(self, project):
        """中のフォルダの Excel も含めて 1 つの表にする。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "売上_20250401.xlsx", [["001", DAY, 100], ["A03", DAY, "1,500"]])
        _make_excel(folder / "下期/売上_20250701.xlsx", [["002", DAY, -5]])
        (folder / "~$売上_20250401.xlsx").write_bytes(b"lock")

        run.run()

        rows = _read_rows(project / "output/明細.sqlite", "明細")
        # 行は相対パスの順に並ぶ（下のフォルダが先）
        assert [row["元のExcel"] for row in rows] == [
            "下期/売上_20250701.xlsx",
            "売上_20250401.xlsx",
            "売上_20250401.xlsx",
        ]
        assert [row["年度"] for row in rows] == ["2025年度"] * 3
        assert [row["ファイルの日付"] for row in rows] == ["2025-07-01", "2025-04-01", "2025-04-01"]
        # 値は文字のまま（001 も 1,500 も変えない。数値への変換はクエリで CAST する）
        assert [row["受付番号"] for row in rows] == ["002", "001", "A03"]
        assert [row["金額"] for row in rows] == ["-5", "100", "1,500"]

    def test_reads_to_last_column_even_if_columns_were_added(self, project):
        """途中に列が増えた Excel も最後の列まで読み、右に貼った数式と、数式だけの行は読まない。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "a.xlsx", [["1", DAY, 100, "=1+1", "x"], [None, None, None, "=1+1"]])
        _make_excel(
            folder / "b.xlsx",
            [["2", DAY, "増", 200, "=1+1"]],
            ["番号", "受付日", "追加", "金額\n（税込） ", "関数"],
        )

        run.run()

        rows = _read_rows(project / "output/明細.sqlite", "明細")
        day = "2025-04-01 00:00:00"
        assert [(row["受付番号"], row["受付日"], row["金額"], row["追加"]) for row in rows] == [
            ("1", day, "100", ""),
            ("2", day, "200", "増"),
        ]

    def test_excel_without_last_column_stops(self, project):
        """最後の列が分からない Excel は、右の数式まで混ぜずに名前を出して止まる。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "a.xlsx", [["1", DAY, 100]])
        _make_excel(folder / "b.xlsx", [["2", DAY, 200]], ["番号", "受付日", "合計"])

        with pytest.raises(ComkenError, match=r"b\.xlsx: 最後の列の見出し.*LAST_COLUMN_NAMES"):
            run.run()

        assert not (project / "output/明細.sqlite").exists()

    def test_changing_last_column_reads_again(self, project, monkeypatch):
        _make_excel(project / "input/2025年度/a.xlsx", [["1", DAY, 100]])
        run.run()

        monkeypatch.setattr(run, "LAST_COLUMN_NAMES", ["受付日"])
        run.run()

        rows = _read_rows(project / "output/明細.sqlite", "明細")
        # 表は 1 つなので、前の列は消さずに空文字のまま残る
        columns = ["年度", "ファイルの日付", "元のExcel", "受付番号", "受付日", "金額"]
        assert list(rows[0]) == columns
        assert [row["受付番号"] for row in rows] == ["1"]
        assert rows[0]["金額"] == ""

    def test_second_run_reads_only_changed_excel(self, project):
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

        rows = _read_rows(project / "output/明細.sqlite", "明細")
        assert [row["受付番号"] for row in rows] == ["a", "b2"]
        after = {path.stem: path.stat().st_ino for path in (project / "output").rglob("*.xlsx.csv")}
        assert after["a.xlsx"] == converted["a.xlsx"]
        assert after["b.xlsx"] != converted["b.xlsx"]

    def test_folder_of_years_runs_every_year(self, project, monkeypatch):
        """中に年度のフォルダがあれば全部の年度を処理し、1 つの表に年度ごとの行が入る。"""
        past = project / "過去分"
        _make_excel(past / "2022年度/売上_20220401.xlsx", [["1", DAY, 10]])
        _make_excel(past / "2022年度/売上_20230331.xlsx", [["2", DAY, 20]])
        added: list[str | None] = ["番号", "受付日", "追加", "金額"]
        _make_excel(past / "23年度/下期/売上_20231001.xlsx", [["3", DAY, "x", 30]], added)
        _set_input(monkeypatch, project, past)

        run.run()

        database = project / "output/明細.sqlite"
        rows = _read_rows(database, "明細")
        # ある年度に無い列は空文字
        assert [(row["年度"], row["受付番号"], row["追加"]) for row in rows] == [
            ("2022年度", "1", ""),
            ("2022年度", "2", ""),
            ("23年度", "3", "x"),
        ]

    def test_keeps_years_that_were_not_processed(self, project, monkeypatch):
        """今回動かさなかった年度の行も、表「明細」に残る。"""
        past = project / "過去分"
        _make_excel(past / "2022年度/売上_20220401.xlsx", [["1", DAY, 10]])
        _set_input(monkeypatch, project, past)
        run.run()

        _make_excel(past / "2025年度/売上_20250401.xlsx", [["2", DAY, 20]])
        _set_input(monkeypatch, project, past / "2025年度")
        run.run()

        database = project / "output/明細.sqlite"
        rows = _read_rows(database, "明細")
        assert [(row["年度"], row["受付番号"]) for row in rows] == [
            ("2022年度", "1"),
            ("2025年度", "2"),
        ]

    def test_excel_outside_year_folders_stops(self, project, monkeypatch):
        """年度のフォルダに入れ忘れた Excel は、黙って飛ばさずに知らせる。"""
        past = project / "過去分"
        _make_excel(past / "2022年度/a.xlsx", [["1", DAY, 10]])
        _make_excel(past / "入れ忘れ.xlsx", [["2", DAY, 20]])
        _set_input(monkeypatch, project, past)

        with pytest.raises(ComkenError, match="入れ忘れ"):
            run.run()

    def test_broken_excel_stops_before_load(self, project):
        """読めない Excel があれば全部の名前を出して止まり、SQLite には何も入れない。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "a.xlsx", [["001", DAY, 100]])
        (folder / "壊れ1.xlsx").write_bytes(b"x")
        (folder / "壊れ2.xlsx").write_bytes(b"x")

        with pytest.raises(ComkenError, match="2 件") as error:
            run.run()

        assert "壊れ1" in str(error.value)
        assert "壊れ2" in str(error.value)
        assert not (project / "output/明細.sqlite").exists()

    def test_dry_run_writes_nothing(self, project):
        _make_excel(project / "input/2025年度/a.xlsx", [["001", DAY, 100]])

        with dry_run():
            run.run()

        assert not (project / "output").exists()

    def test_loading_same_year_twice_does_not_duplicate_rows(self, project):
        """同じ年度をもう一度入れても行が二重にならない。Excel を差し替えると新しい値になる。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "売上_20250401.xlsx", [["001", DAY, 100]])
        database = project / "output/明細.sqlite"
        run.run()

        _make_excel(folder / "売上_20250401.xlsx", [["002", DAY, 200]])
        later = (folder / "売上_20250401.xlsx").stat().st_mtime + 10
        os.utime(folder / "売上_20250401.xlsx", (later, later))
        run.run()

        rows = _read_rows(database, "明細")
        assert [row["受付番号"] for row in rows] == ["002"]

    def test_same_fingerprint_skips_loading(self, project, monkeypatch, caplog):
        """指紋が同じなら入れ直さない。RENAME_COLUMNS を変えるとそのファイルだけ入れ直す。"""
        caplog.set_level(logging.INFO)
        folder = project / "input/2025年度"
        _make_excel(folder / "売上_20250401.xlsx", [["001", DAY, 100]])
        database = project / "output/明細.sqlite"
        run.run()
        before = _read_rowids(database, "明細")

        run.run()

        assert "変わらず 1 件" in caplog.text
        # 入れ直さないので、行も rowid も変わらない
        assert _read_rowids(database, "明細") == before

        # 見出しが変わると指紋も変わるので、入れ直す
        monkeypatch.setattr(run, "RENAME_COLUMNS", {"番号": "受付番号2"})
        run.run()

        rows = _read_rows(database, "明細")
        assert [row["元のExcel"] for row in rows] == ["売上_20250401.xlsx"]
        assert "受付番号2" in rows[0]

    def test_added_excel_only_adds_its_rows(self, project):
        """毎日 Excel を足したとき、そのファイルの行だけが増えて、ほかの行は消えない。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "a.xlsx", [["001", DAY, 100]])
        run.run()
        database = project / "output/明細.sqlite"
        before = _read_rowids(database, "明細")

        _make_excel(folder / "b.xlsx", [["002", DAY, 200]])
        run.run()

        rows = _read_rows(database, "明細")
        assert [row["受付番号"] for row in rows] == ["001", "002"]
        # 前のファイルの行は DELETE されていない（rowid も同じまま）
        assert _read_rowids(database, "明細")[0] == before[0]

    def test_deleted_excel_removes_its_rows(self, project):
        """フォルダから消した Excel の行は、明細からも消える。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "a.xlsx", [["001", DAY, 100]])
        _make_excel(folder / "b.xlsx", [["002", DAY, 200]])
        run.run()
        database = project / "output/明細.sqlite"

        (folder / "b.xlsx").unlink()
        run.run()

        rows = _read_rows(database, "明細")
        assert [row["受付番号"] for row in rows] == ["001"]

    def test_writes_aggregate_from_the_detail_table(self, project):
        """集計の SQL（FROM 明細）が今まで通り集計.xlsx になる。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "売上_20250401.xlsx", [["001", DAY, 100]])
        queries = project / "queries"
        queries.mkdir(parents=True, exist_ok=True)
        (queries / "集計.sql").write_text(
            "SELECT 年度, SUM(CAST(金額 AS INTEGER)) AS 合計 FROM 明細 GROUP BY 年度",
            encoding="utf-8",
        )

        run.run()

        workbook = load_workbook(project / "output/集計.xlsx")
        rows = list(workbook["集計"].values)
        assert rows == [("年度", "合計"), ("2025年度", 100)]

    def test_missing_output_folder_stops(self, project, monkeypatch):
        """config.ini に OUTPUT_FOLDER が無いと、comken の設定エラーで止まる。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "a.xlsx", [["001", DAY, 100]])
        path = project / "出力先無し.ini"
        path.write_text("[FILES]\nINPUT_FOLDER = ./input/2025年度\n", encoding="utf-8")
        monkeypatch.setattr(run, "config", Config(path))

        with pytest.raises(ConfigKeyNotFoundError, match="OUTPUT_FOLDER"):
            run.run()

    def test_database_path_outside_output_folder(self, project, monkeypatch):
        """DATABASE_PATH を OUTPUT_FOLDER の外にしても、そこに SQLite ができる。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "a.xlsx", [["001", DAY, 100]])
        path = project / "別置き.ini"
        path.write_text(
            "[FILES]\n"
            "INPUT_FOLDER = ./input/2025年度\n"
            "OUTPUT_FOLDER = ./output\n"
            "DATABASE_PATH = ./database/明細.sqlite\n"
            "QUERY_FOLDER = ./queries\n"
            "RESULT_PATH = ./output/集計.xlsx\n",
            encoding="utf-8",
        )
        monkeypatch.setattr(run, "config", Config(path))

        run.run()

        database = project / "database/明細.sqlite"
        assert database.exists()
        assert [row["受付番号"] for row in _read_rows(database, "明細")] == ["001"]
        # CSV は OUTPUT_FOLDER の中、SQLite は DATABASE_PATH の場所
        assert not (project / "output/明細.sqlite").exists()

    def test_result_path_outside_output_folder(self, project, monkeypatch):
        """RESULT_PATH を OUTPUT_FOLDER の外にしても、そこに集計の Excel ができる。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "a.xlsx", [["001", DAY, 100]])
        queries = project / "queries"
        queries.mkdir(parents=True, exist_ok=True)
        (queries / "集計.sql").write_text(
            "SELECT 年度, SUM(CAST(金額 AS INTEGER)) AS 合計 FROM 明細 GROUP BY 年度",
            encoding="utf-8",
        )
        path = project / "別置き.ini"
        path.write_text(
            "[FILES]\n"
            "INPUT_FOLDER = ./input/2025年度\n"
            "OUTPUT_FOLDER = ./output\n"
            "DATABASE_PATH = ./output/明細.sqlite\n"
            "QUERY_FOLDER = ./queries\n"
            "RESULT_PATH = ./report/集計.xlsx\n",
            encoding="utf-8",
        )
        monkeypatch.setattr(run, "config", Config(path))

        run.run()

        workbook = load_workbook(project / "report/集計.xlsx")
        assert list(workbook["集計"].values) == [("年度", "合計"), ("2025年度", 100)]
        # CSV は OUTPUT_FOLDER の中、集計の Excel は RESULT_PATH の場所
        assert not (project / "output/集計.xlsx").exists()


class TestSteps:
    """3 つの工程を分けて動かできること。"""

    def test_make_csvs_only_creates_csv(self, project):
        """csv 工程だけなら、CSV だけができる。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "売上_20250401.xlsx", [["001", DAY, 100]])
        _make_query(project)

        run.make_csvs()

        assert [path.name for path in (project / "output").rglob("*.csv")] == [
            "売上_20250401.xlsx.csv"
        ]
        assert not (project / "output/明細.sqlite").exists()
        assert not (project / "output/集計.xlsx").exists()

    def test_three_steps_together_are_same_as_run(self, project, monkeypatch):
        """csv → load → report を順に呼んでも、まとめて動かしたのと同じ結果になる。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "売上_20250401.xlsx", [["001", DAY, 100], ["002", DAY, 200]])
        _make_query(project)

        run.make_csvs()
        run.load_database()
        run.write_report()
        rows = _read_rows(project / "output/明細.sqlite", "明細")
        values = list(load_workbook(project / "output/集計.xlsx")["集計"].values)

        # 別のフォルダに同じ Excel を置き、まとめて動かした結果を比べる
        other = project / "まとめて"
        _make_excel(
            other / "input/2025年度/売上_20250401.xlsx", [["001", DAY, 100], ["002", DAY, 200]]
        )
        _make_query(other)
        _set_paths(monkeypatch, other)

        run.run()

        assert _read_rows(other / "output/明細.sqlite", "明細") == rows
        assert list(load_workbook(other / "output/集計.xlsx")["集計"].values) == values

    def test_load_database_stops_when_csv_is_missing(self, project):
        """CSV が無いのに load 工程を動かすと、名前を出して止まる。"""
        _make_excel(project / "input/2025年度/売上_20250401.xlsx", [["001", DAY, 100]])

        with pytest.raises(ComkenError) as error:
            run.load_database()

        assert "売上_20250401.xlsx" in str(error.value)
        assert "python main.py csv" in str(error.value)
        assert not (project / "output/明細.sqlite").exists()

    def test_load_database_stops_when_excel_is_newer_than_csv(self, project):
        """Excel を差し替えた（更新日時が変わった）あと、CSV を作り直さず load すると止まる。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "売上_20250401.xlsx", [["001", DAY, 100]])
        run.make_csvs()
        # Excel を差し替える（更新日時が変わる）
        later = (folder / "売上_20250401.xlsx").stat().st_mtime + 10
        os.utime(folder / "売上_20250401.xlsx", (later, later))

        with pytest.raises(ComkenError, match="古い"):
            run.load_database()

    def test_write_report_stops_when_database_is_missing(self, project):
        """SQLite が無いのに report 工程を動かすと、止まる。"""
        with pytest.raises(ComkenError, match=r"python main\.py load"):
            run.write_report()

        assert not (project / "output/明細.sqlite").exists()

    def test_write_report_works_without_input_folder(self, project, monkeypatch):
        """Excel が無くても、SQLite と SQL があれば集計できる。"""
        database = project / "output/明細.sqlite"
        database.parent.mkdir(parents=True, exist_ok=True)
        with closing(sqlite3.connect(database)) as connection:
            connection.execute('CREATE TABLE "明細" ("年度" TEXT, "金額" TEXT)')
            connection.execute(
                'INSERT INTO "明細" ("年度", "金額") VALUES (?, ?)', ("2025年度", "100")
            )
            connection.commit()
        _make_query(project)
        # INPUT_FOLDER の無い設定にする（Excel が無い PC でも集計できるように）
        path = project / "input無し.ini"
        path.write_text(
            "[FILES]\n"
            "OUTPUT_FOLDER = ./output\n"
            "DATABASE_PATH = ./output/明細.sqlite\n"
            "QUERY_FOLDER = ./queries\n"
            "RESULT_PATH = ./output/集計.xlsx\n",
            encoding="utf-8",
        )
        monkeypatch.setattr(run, "config", Config(path))

        run.write_report()

        values = list(load_workbook(project / "output/集計.xlsx")["集計"].values)
        assert values == [("年度", "合計"), ("2025年度", 100)]


class TestMain:
    """main.py の引数で工程を分けたとき。"""

    def test_steps_are_the_three_functions(self):
        """STEPS の中身は、3 つの工程の関数。"""
        assert list(run.STEPS) == ["csv", "load", "report"]
        assert run.STEPS["csv"] is run.make_csvs
        assert run.STEPS["load"] is run.load_database
        assert run.STEPS["report"] is run.write_report

    def test_step_argument_calls_only_that_step(self, monkeypatch):
        """csv / load / report の引数を渡すと、その工程だけが呼ばれる。"""
        for step in ("csv", "load", "report"):
            called = _record_steps(monkeypatch)

            main_module.main(main_module.parse_args([step]).step)

            assert called == [step]

    def test_without_argument_calls_run(self, monkeypatch):
        """工程の指定が無ければ、3 つを順に動かす（今まで通り）。"""
        called: list[str] = []
        monkeypatch.setattr(run, "run", lambda: called.append("全部"))

        main_module.main(main_module.parse_args([]).step)

        assert called == ["全部"]

    def test_unknown_argument_stops(self):
        """知らない工程の指定は、argparse がエラーにする。"""
        with pytest.raises(SystemExit):
            main_module.parse_args(["第四条"])
