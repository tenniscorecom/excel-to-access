# excel-to-access

年度分の大きな Excel（1 つ 23MB ほど、年度で 8〜9GB）から 1 シートだけを抜き出して CSV にし、
**明細を全部 SQLite に入れて**、集計の結果を Excel に出すツールです。

```
年度のフォルダ（Excel 約 400 個、8〜9GB）。「過去分」のように何年度分もまとめて渡してもよい
  ↓ 1 シートだけ抜き出す（CPU の数だけ並行。変わっていない Excel は飛ばす）
output/年度/Excelごと/明細_1行目/〇〇.xlsx.csv
  ↓ 見出しの付け替え・番号付け・列そろえ
output/明細.sqlite の表「明細」（全部の年度を 1 つに。年度は「年度」列で見分ける）
  ↓ 増えた・変わった・消えた Excel の分だけ直す（1 ファイル 1 トランザクション）
queries/ の .sql を 1 つずつ実行
  ↓
output/集計.xlsx（.sql 1 つにつき 1 シート）
```

明細は Access ではなく SQLite に入れるので、Access の 2GB 制限には当たりません。
年度で 10GB ほどなら、全部入れられます。
年度ごとに入れ直すのではなく、Excel 1 ファイルごとに直します。毎日 Excel を足すときは、
その日の分だけ入るので、年度分の空きを一時的に要りません。

## 3 つの工程を分けて動かす

処理は 3 つに分かれていて、それぞれ単独で動かせます。

| 動かすもの | すること |
|---|---|
| `実行.bat` | 全部（今まで通り） |
| `CSVにする.bat` | Excel → CSV だけ |
| `SQLiteに入れる.bat` | CSV → SQLite だけ |
| `集計する.bat` | 集計の SQL → 集計の Excel だけ |

Python から直接なら `python main.py csv` / `python main.py load` / `python main.py report` です。
引数を書かない `python main.py` は 3 つを順に動かします。

- Excel を読むのは CSV にする工程だけ。集計の SQL を直したときは、集計する工程だけ動かせば足ります
- CSV にする工程を動かしていないとき（Excel を差し替えたときも同じ）、SQLite に入れる工程は止まります
- 集計する工程は Excel を読まない。Excel が無い PC でも動きます

| 読む人 | ファイル |
|---|---|
| 実行する人 | [docs/使い方.md](docs/使い方.md) |
| 保守する人 | [docs/仕様書.md](docs/仕様書.md) |
| エラーが出た人 | [docs/ERRORS.md](docs/ERRORS.md) |

## ファイル

| ファイル | 中身 |
|---|---|
| **`config.ini`** | **入力・出力・SQLite・集計の SQL と Excel の場所（PC ごとに違うため）** |
| **`src/constants.py`** | **直すところ。読むシート・列・速さ** |
| `src/run.py` | 3 つの工程（CSV にする・SQLite に入れる・集計する） |
| `src/convert.py` | Excel の 1 シート → Excel ごとの CSV |
| `src/sheet.py` | Excel の 1 シートを速く読む |
| `src/load.py` | Excel ごとの CSV → SQLite の表「明細」（全部の年度を 1 つに） |
| `src/report.py` | `queries/` の `.sql` → `集計.xlsx` |
| `queries/集計.sql.例` | 集計の SQL の見本（`.sql` で終わらないので実行されない） |

## 開発

```powershell
python -m ruff check .
python -m pytest tests
```

`PYTHONPATH` に comken の場所が要ります。comken を移したら `launch.bat`（4 つの bat が呼ぶ起動の本体）と `.vscode/settings.json` の 2 つを直します。
