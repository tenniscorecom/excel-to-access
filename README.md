# excel-to-access

年度分の大きな Excel（1 つ 23MB ほど、年度で 8〜9GB）から 1 シートだけを抜き出して CSV にし、
**明細を全部 SQLite に入れて**、集計の結果を Excel に出すツールです。

```
年度のフォルダ（Excel 約 400 個、8〜9GB）。「過去分」のように何年度分もまとめて渡してもよい
  ↓ 1 シートだけ抜き出す（CPU の数だけ並行。変わっていない Excel は飛ばす）
output/年度/Excelごと/明細_1行目/〇〇.xlsx.csv
  ↓ 見出しの付け替え・番号付け・列そろえ
output/明細.sqlite の表「明細」（全部の年度を 1 つに。年度は「年度」列で見分ける）
queries/ の .sql を 1 つずつ実行
  ↓
output/集計.xlsx（.sql 1 つにつき 1 シート）
```

明細は Access ではなく SQLite に入れるので、Access の 2GB 制限には当たりません。
年度で 10GB ほどなら、全部入れられます。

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
| `src/run.py` | 全体の流れ |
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

`PYTHONPATH` に comken の場所が要ります。comken を移したら `実行.bat` と `.vscode/settings.json` の 2 つを直します。
