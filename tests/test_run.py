"""年度の Excel → SQLite（明細）→ 集計 の流れを、本物の Excel と本物の SQLite で確かめる。"""

import datetime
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

DAY = datetime.datetime(2025, 4, 1)  # noqa: DTZ001  # Excel の日時はタイムゾーンを持たない
CONFIG_TEXT = (
    "[FILES]\n"
    "INPUT_FOLDER = ./input/2025年度\n"
    "DATABASE_PATH = ./output/明細.sqlite\n"
    "QUERY_FOLDER = ./queries\n"
    "TABLE_QUERY_FOLDER = ./tables\n"
    "RESULT_PATH = ./output/集計.xlsx\n"
    "\n"
    "[EXCEL]\n"
    "SHEET_NAME = 明細\n"
    "HEADER_ROW = 1\n"
    "LAST_COLUMN_NAMES = [金額, 金額（税込）]\n"
    "\n"
    "[REPORT]\n"
    "TARGET_DATES = [2025-04-01]\n"
)


def _make_excel(path: Path, rows: list[list[object]]) -> None:
    """Excel 1 個作る。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "明細"
    sheet.append(["番号", "受付日", "金額"])
    for row in rows:
        sheet.append(row)
    workbook.save(path)


def _read_rows(database_path: Path, name: str = "明細") -> list[dict[str, str]]:
    """SQLite の表を全部読み出す。"""
    with closing(sqlite3.connect(database_path)) as connection:
        connection.row_factory = sqlite3.Row
        rows = connection.execute(f'SELECT * FROM "{name}" ORDER BY rowid').fetchall()
    return [dict(row) for row in rows]


def _read_rowids(database_path: Path, name: str = "明細") -> list[int]:
    """SQLite の表の行の rowid を、並び順で返す。"""
    with closing(sqlite3.connect(database_path)) as connection:
        rows = connection.execute(f'SELECT rowid FROM "{name}" ORDER BY rowid').fetchall()
    return [row[0] for row in rows]


def _write_config(monkeypatch: pytest.MonkeyPatch, project: Path) -> None:
    """config.ini を作って、run.config を差し替える。"""
    path = project / "config.ini"
    path.write_text(CONFIG_TEXT, encoding="utf-8")
    monkeypatch.setattr(run, "config", Config(path))


@pytest.fixture
def project(tmp_path, monkeypatch):
    _write_config(monkeypatch, tmp_path)
    return tmp_path


class TestRun:
    def test_loads_excels_into_detail_table(self, project):
        """Excel を読んで、表「明細」に入る。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "売上_20250401.xlsx", [["001", DAY, 100], ["A03", DAY, "1,500"]])

        run.load_database()

        rows = _read_rows(project / "output/明細.sqlite")
        assert [row["年度"] for row in rows] == ["2025年度"] * 2
        assert [row["初日"] for row in rows] == ["2025-04-01"] * 2
        assert [row["終了日"] for row in rows] == ["", ""]
        assert [row["初出のExcel"] for row in rows] == ["売上_20250401.xlsx"] * 2
        # 値は文字のまま（001 も 1,500 も変えない。数値への変換はクエリで CAST する）
        assert [row["番号"] for row in rows] == ["001", "A03"]
        assert [row["金額"] for row in rows] == ["100", "1,500"]

    def test_reads_to_last_column_even_if_columns_were_added(self, project):
        """途中に列が増えた Excel も、最後の列まで読む。"""
        folder = project / "input/2025年度"
        path = folder / "b_20250401.xlsx"
        path.parent.mkdir(parents=True, exist_ok=True)
        workbook = Workbook()
        sheet = workbook.active
        assert sheet is not None
        sheet.title = "明細"
        sheet.append(["番号", "受付日", "追加", "金額\n（税込） ", "関数"])
        sheet.append(["002", DAY, "増", 200, "=1+1"])
        workbook.save(path)

        run.load_database()

        rows = _read_rows(project / "output/明細.sqlite")
        assert [(row["番号"], row["金額"], row["追加"]) for row in rows] == [("002", "200", "増")]

    def test_excel_without_last_column_stops(self, project):
        """最後の列が分からない Excel は、名前を出して止まる。"""
        folder = project / "input/2025年度"
        path = folder / "b_20250401.xlsx"
        path.parent.mkdir(parents=True, exist_ok=True)
        workbook = Workbook()
        sheet = workbook.active
        assert sheet is not None
        sheet.title = "明細"
        sheet.append(["番号", "受付日", "合計"])
        sheet.append(["002", DAY, 200])
        workbook.save(path)

        message = r"b_20250401\.xlsx: 最後の列の見出し.*LAST_COLUMN_NAMES"
        with pytest.raises(ComkenError, match=message):
            run.load_database()

    def test_folder_of_years_runs_every_year(self, project, monkeypatch):
        """年に年度のフォルダがあれば、全部の年度を処理する。"""
        past = project / "過去分"
        _make_excel(past / "2022年度/売上_20220401.xlsx", [["1", DAY, 10]])
        _make_excel(past / "23年度/下期/売上_20231001.xlsx", [["3", DAY, 30]])
        text = CONFIG_TEXT.replace("./input/2025年度", str(past))
        path = project / "過去分.ini"
        path.write_text(text, encoding="utf-8")
        monkeypatch.setattr(run, "config", Config(path))

        run.load_database()

        rows = _read_rows(project / "output/明細.sqlite")
        assert [(row["年度"], row["番号"]) for row in rows] == [
            ("2022年度", "1"),
            ("23年度", "3"),
        ]

    def test_excel_outside_year_folders_stops(self, project, monkeypatch):
        """年度のフォルダに入れ忘れた Excel は、黙って飛ばさずに知らせる。"""
        past = project / "過去分"
        _make_excel(past / "2022年度/売上_20220401.xlsx", [["1", DAY, 10]])
        _make_excel(past / "入れ忘れ_20250401.xlsx", [["2", DAY, 20]])
        text = CONFIG_TEXT.replace("./input/2025年度", str(past))
        path = project / "過去分.ini"
        path.write_text(text, encoding="utf-8")
        monkeypatch.setattr(run, "config", Config(path))

        with pytest.raises(ComkenError, match="入れ忘れ"):
            run.load_database()

    def test_broken_excel_stops_before_load(self, project):
        """読めない Excel があれば、名前を出して止まる。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "売上_20250401.xlsx", [["001", DAY, 100]])
        (folder / "壊れ1_20250402.xlsx").write_bytes(b"x")
        (folder / "壊れ2_20250402.xlsx").write_bytes(b"x")

        with pytest.raises(ComkenError, match="読めない Excel") as error:
            run.load_database()

        assert "壊れ1" in str(error.value)
        assert "壊れ2" in str(error.value)

    def test_dry_run_writes_nothing(self, project):
        _make_excel(project / "input/2025年度/売上_20250401.xlsx", [["001", DAY, 100]])

        with dry_run():
            run.load_database()

        assert not (project / "output").exists()

    def test_adding_a_day_only_adds_that_day(self, project):
        """毎日 Excel を足したとき、その日の分だけ入る（前の日の行は消えない）。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "売上_20250401.xlsx", [["001", DAY, 100]])
        run.load_database()
        database = project / "output/明細.sqlite"
        before = _read_rowids(database)

        _make_excel(folder / "売上_20250402.xlsx", [["001", DAY, 100], ["002", DAY, 200]])
        run.load_database()

        rows = _read_rows(database)
        # 001 は同じ行が続いている（増えない）。002 は 2 日目から現れる
        assert [row["番号"] for row in rows] == ["001", "002"]
        assert [row["初日"] for row in rows] == ["2025-04-01", "2025-04-02"]
        assert [row["終了日"] for row in rows] == ["", ""]
        # 前の日の行は消えない（rowid も同じまま）
        assert _read_rowids(database)[0] == before[0]

    def test_writes_aggregate_from_the_detail_table(self, project):
        """集計の SQL（FROM 対象日の明細）が集計.xlsx になる。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "売上_20250401.xlsx", [["001", DAY, 100]])
        queries = project / "queries"
        queries.mkdir(parents=True, exist_ok=True)
        (queries / "集計.sql").write_text(
            "SELECT 番号, COUNT(*) AS 件数 FROM 対象日の明細 GROUP BY 番号",
            encoding="utf-8",
        )

        run.run()

        workbook = load_workbook(project / "output/集計.xlsx")
        rows = list(workbook["集計"].values)
        assert rows == [
            ("対象日", "基準日", "番号", "件数"),
            ("2025-04-01", "2025-04-01", "001", 1),
        ]

    def test_stops_when_database_key_is_missing(self, project, monkeypatch):
        """config.ini に DATABASE_PATH が無いと、comken の設定エラーで止まる。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "売上_20250401.xlsx", [["001", DAY, 100]])
        path = project / "出力先無し.ini"
        path.write_text("[FILES]\nINPUT_FOLDER = ./input/2025年度\n", encoding="utf-8")
        monkeypatch.setattr(run, "config", Config(path))

        with pytest.raises(ConfigKeyNotFoundError, match="DATABASE_PATH"):
            run.load_database()

    def test_stops_when_report_section_is_missing(self, project, monkeypatch):
        """config.ini に [REPORT] が無いと、対処つきのエラーで止まる。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "売上_20250401.xlsx", [["001", DAY, 100]])
        run.load_database()
        path = project / "節無し.ini"
        path.write_text(CONFIG_TEXT.split("[REPORT]")[0], encoding="utf-8")
        monkeypatch.setattr(run, "config", Config(path))

        with pytest.raises(ComkenError, match="\\[REPORT\\]"):
            run.write_report()

    def test_stops_when_target_dates_key_is_missing(self, project, monkeypatch):
        """[REPORT] は有るが TARGET_DATES が無いと、対処つきのエラーで止まる。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "売上_20250401.xlsx", [["001", DAY, 100]])
        run.load_database()
        path = project / "日付無し.ini"
        path.write_text(CONFIG_TEXT.split("[REPORT]")[0] + "[REPORT]\n", encoding="utf-8")
        monkeypatch.setattr(run, "config", Config(path))

        with pytest.raises(ComkenError, match="TARGET_DATES"):
            run.write_report()


class TestSteps:
    def test_load_step_only_writes_database(self, project):
        """load 工程だけなら、SQLite だけができる。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "売上_20250401.xlsx", [["001", DAY, 100]])
        queries = project / "queries"
        queries.mkdir(parents=True, exist_ok=True)
        (queries / "集計.sql").write_text("SELECT 番号 FROM 対象日の明細", encoding="utf-8")

        run.load_database()

        assert (project / "output/明細.sqlite").exists()
        assert not (project / "output/集計.xlsx").exists()

    def test_report_step_only_writes_report(self, project):
        """report 工程だけなら、集計の Excel だけができる。"""
        folder = project / "input/2025年度"
        _make_excel(folder / "売上_20250401.xlsx", [["001", DAY, 100]])
        run.load_database()
        queries = project / "queries"
        queries.mkdir(parents=True, exist_ok=True)
        (queries / "集計.sql").write_text("SELECT 番号 FROM 対象日の明細", encoding="utf-8")

        run.write_report()

        assert (project / "output/集計.xlsx").exists()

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
            connection.execute(
                'CREATE TABLE "明細" ("年度" TEXT, "初日" TEXT, "終了日" TEXT, '
                '"初出のExcel" TEXT, "行の指紋" TEXT, "番号" TEXT)'
            )
            connection.execute(
                'INSERT INTO "明細" VALUES (?, ?, ?, ?, ?, ?)',
                ("2025年度", "2025-04-01", "", "a.xlsx", "f", "001"),
            )
            connection.execute(
                'CREATE TABLE "取込記録" ("年度" TEXT, "日付" TEXT, "指紋" TEXT, "行数" INTEGER, '
                'PRIMARY KEY ("年度", "日付"))'
            )
            connection.execute(
                'INSERT INTO "取込記録" VALUES (?, ?, ?, ?)',
                ("2025年度", "2025-04-01", "f", 1),
            )
            connection.commit()
        queries = project / "queries"
        queries.mkdir(parents=True, exist_ok=True)
        (queries / "集計.sql").write_text("SELECT 番号 FROM 対象日の明細", encoding="utf-8")
        # INPUT_FOLDER の無い設定にする（Excel が無い PC でも集計できるように）
        path = project / "input無し.ini"
        path.write_text(
            CONFIG_TEXT.replace("INPUT_FOLDER = ./input/2025年度\n", ""), encoding="utf-8"
        )
        monkeypatch.setattr(run, "config", Config(path))

        run.write_report()

        values = list(load_workbook(project / "output/集計.xlsx")["集計"].values)
        assert values == [("対象日", "基準日", "番号"), ("2025-04-01", "2025-04-01", "001")]


class TestMain:
    def test_steps_are_the_two_functions(self):
        """STEPS の中身は、2 つの工程の関数。"""
        assert list(run.STEPS) == ["load", "report"]
        assert run.STEPS["load"] is run.load_database
        assert run.STEPS["report"] is run.write_report

    def test_step_argument_calls_only_that_step(self, monkeypatch):
        """load / report の引数を渡すと、その工程だけが呼ばれる。"""
        for step in ("load", "report"):
            called: list[str] = []
            monkeypatch.setitem(
                run.STEPS, step, lambda name=step, called=called: called.append(name)
            )

            main_module.main(main_module.parse_args([step]).step)

            assert called == [step]

    def test_without_argument_calls_run(self, monkeypatch):
        """工程の指定が無ければ、2 つを順に動かす。"""
        called: list[str] = []
        monkeypatch.setattr(run, "run", lambda: called.append("全部"))

        main_module.main(main_module.parse_args([]).step)

        assert called == ["全部"]

    def test_csv_step_is_gone(self):
        """csv 工程は無い（Excel から直接 SQLite に入れる）。"""
        with pytest.raises(SystemExit):
            main_module.parse_args(["csv"])

    def test_unknown_argument_stops(self):
        """知らない工程の指定は、argparse がエラーにする。"""
        with pytest.raises(SystemExit):
            main_module.parse_args(["第四条"])


class TestExcelSettings:
    @pytest.mark.parametrize(
        ("written", "expected"),
        [("[金額, 金額（税込）]", ("金額", "金額（税込）")), ("金額", ("金額",))],
    )
    def test_last_column_names(self, tmp_path, monkeypatch, written, expected):
        """[ ] を付けずに 1 つだけ書いても、1 文字ずつに分けず 1 つの名前として読む。"""
        path = tmp_path / "config.ini"
        path.write_text(f"[EXCEL]\nLAST_COLUMN_NAMES = {written}\n", encoding="utf-8")
        monkeypatch.setattr(run, "config", Config(path))

        assert run._last_column_names() == expected
