# excel-to-access

年度の Excel（1 つ 23MB ほど、年度で 8〜9GB）から 1 シートだけを抜き出し、**明細を SQLite に全部入れ**、
**対象日ごとの全件**を集計して Excel に出すツールです。

```
年度のフォルダ（Excel 約 400 個、8〜9GB）。「過去分」のように何年度分もまとめて渡してもよい
  ↓ Excel を並行して読む（CPU の数だけ。変わっていない日は飛ばす）
output/明細.sqlite の表「明細」（全部の年度を 1 つに。行ごとに「いつからいつまであったか」を持つ）
  ↓ 対象日ごとに「その日の全件」を一時表「対象日の明細」にする
tables/ の .sql を実行して、判定の列を足した表を作る
  ↓ queries/ の .sql を実行
output/集計.xlsx（.sql 1 つにつき 1 シート。対象日ごとに縦に積む）
```

明細は Access ではなく SQLite に入れるので、Access の 2GB 制限には当たりません。
年度で 10GB ほどなら、全部入れられます。

**明細は行の有効期間で持ちます。** 1 行は「全く同じ中身の行が、初日から、終了日の前日まで毎日あった」を
表します。毎日の Excel をそのまま入れるのではなく、前の日と変わらない行は持ち越します。
だから、1 年分の Excel を毎日入れ直さなくても、「2026-11-15 と去年の 2025-11-15 の全件」を出せます。

## 2 つの工程を分けて動かす

処理は 2 つに分かれていて、それぞれ単独で動かせます。

| 動かすもの | すること |
|---|---|
| `実行.bat` | 全部（今まで通り） |
| `SQLiteに入れる.bat` | Excel → SQLite だけ |
| `集計する.bat` | 集計の SQL → 集計の Excel だけ |

Python から直接なら `python main.py load` / `python main.py report` です。
引数を書かない `python main.py` は 2 つを順に動かします。

- Excel を読むのは SQLite に入れる工程だけ。集計の SQL を直したときは、集計する工程だけ動かせば足ります
- 集計する工程は Excel を読まない。Excel が無い PC でも動きます

| 読む人 | ファイル |
|---|---|
| 実行する人 | [docs/使い方.md](docs/使い方.md) |
| 保守する人 | [docs/仕様書.md](docs/仕様書.md) |
| エラーが出た人 | [docs/ERRORS.md](docs/ERRORS.md) |

## ファイル

| ファイル | 中身 |
|---|---|
| `launch.bat` | 起動の本体。各 bat はこれを呼ぶ。引数で工程を選べる（load / report） |
| **`config.ini`** | **直すところ。入力・SQLite・集計の SQL と Excel の場所、読むシート・見出しの行・最後の列、対象日** |
| `src/run.py` | 2 つの工程（SQLite に入れる・集計する）。先頭に見出しの付け替え（`RENAME_COLUMNS`） |
| `src/sheet.py` | Excel の 1 シートを速く読む |
| `src/columns.py` | Excel の見出しを、付け替え・番号付け・検査まで終える |
| `src/load.py` | Excel → SQLite の表「明細」（行の有効期間を持つ）。先頭に同時に動かす本数（`WORKER_COUNT`） |
| `src/report.py` | 対象日ごとの全件 → 集計の Excel |
| `queries/集計.sql.例` | 集計の SQL の見本（`.sql` で終わらないので実行されない） |
| `tables/01_判定.sql.例` | 判定の列を足した表の SQL の見本（`.sql` で終わらないので実行されない） |

## 開発

```powershell
python -m ruff check .
python -m pytest tests
```

`PYTHONPATH` に comken の場所が要ります。comken を移したら PC の環境変数 `PYTHONPATH` と `.vscode/settings.json` の 2 つを直します。
