# excel-to-access

年度分の大きな Excel（1 つ 23MB ほど、年度で 8〜9GB）から 1 シートだけを抜き出して四半期ごとの CSV にまとめ、
Access には処理した結果だけを保存するツールです。

```
年度のフォルダ（Excel 約 400 個、8〜9GB）。「過去分」のように何年度分もまとめて渡してもよい
  ↓ 1 シートだけ抜き出す（CPU の数だけ並行。変わっていない Excel は飛ばす）
output/2025年度/2025年04-06月.csv など 4 つ ＋ schema.ini
  ↓ Access はリンクで読むだけ（取り込まない）
Access の結果の表（T_集計 など）だけが増える
```

明細を Access に入れないので、Access の 2GB 制限に当たるのは**結果の表の合計**だけです。

| 読む人 | ファイル |
|---|---|
| 実行する人 | [docs/使い方.md](docs/使い方.md) |
| 保守する人 | [docs/仕様書.md](docs/仕様書.md) |
| エラーが出た人 | [docs/ERRORS.md](docs/ERRORS.md) |

## ファイル

| ファイル | 中身 |
|---|---|
| **`src/constants.py`** | **直すところ。読むシート・列・出力先・Access の場所・速さ** |
| `src/run.py` | 全体の流れと、Access との件数の突き合わせ |
| `src/convert.py` | Excel の 1 シート → Excel ごとの CSV |
| `src/sheet.py` | Excel の 1 シートを速く読む |
| `src/merge.py` | Excel ごとの CSV → 四半期の CSV と `schema.ini` |
| `access/YearImport.bas` | Access に入れる VBA |
| `access/クエリ例.sql` | Access に保存するクエリの見本 |

## 開発

```powershell
python -m ruff check .
python -m pytest tests
```

`PYTHONPATH` に comken の場所が要ります。comken を移したら `実行.bat` と `.vscode/settings.json` の 2 つを直します。
