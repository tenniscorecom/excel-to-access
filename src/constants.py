"""直すところ。読む Excel・場所・速さを変えるときは、このファイルだけを直す。

実行のたびに変える「どの年度を処理するか」（INPUT_FOLDER）だけは、``config.ini`` にある。
"""

import os
from pathlib import Path

from comken.core.files import project_dir

# ━━ 1. 読む Excel ━━

# この下の 3 つは、変えると Excel を全部読み直す。
# 読むシートの名前と、見出しが何行目にあるか
SHEET_NAME = "明細"
HEADER_ROW = 1
# 読むのはこの列まで。見出しの文字ではなく、列記号（Excel の上に出ている A、B、… BP）で書く。
# これより右は、見出しや数式が入っていても読まない。
# 列の数が違う Excel が混ざっていると、必要な列まで切れてしまうことがあるので、
# この列の見出しが Excel によって違うときは、ログに警告を出す
LAST_COLUMN = "BP"
# 列の名前の付け替え。"列記号": "付けたい名前" を 1 行ずつ書く。例:
#   "BJ": "備考（受付）",
#   "BK": "備考（完了）",
# Excel の見出しが何であっても（空でも）、その列はここに書いた名前になる。
# 列の位置が違う Excel が混ざっていると別の列に名前が付くので、元の見出しが
# Excel によって違うときは、ログに警告を出す。
# ここに書かない列は Excel の見出しのまま。同じ見出しは左から 備考、備考_2、備考_3 になる
RENAME_COLUMNS: dict[str, str] = {}

# ━━ 2. 場所 ━━

# CSV の出力先。この下に年度のフォルダができる。1 年度で 10GB ほど空けておく（5 年度なら 50GB）。
# 共有フォルダではなく、動かす PC の中にする（Access が何GBも読むため）
OUTPUT_FOLDER: Path = project_dir() / "output"
# 結果をためる Access。書き方の例: Path(r"C:\作業\結果.accdb")
# None にすると、CSV を作るところまでで終わる
ACCESS_PATH: Path | None = None
# 何年度分もまとめて処理するとき、名前がこれで終わるフォルダを 1 年度分とみなす
YEAR_FOLDER_SUFFIX = "年度"

# ━━ 3. 大きさと速さ ━━

# CSV 1 つに入れる月数。3 = 四半期、1 = 月ごと。
# Access は CSV の 4GB を超えた分の行をエラーも出さずに捨てるので、4GB に近ければ 1 にする
MONTHS_PER_CSV = 3
# 同時に動かす本数。CPU の数より増やしても速くならない。メモリは 1 本で 200MB ほど使うので、
# 8GB の PC でも動くよう 16 本までにする。ほかの作業が重くなるときは 4 などに減らす
WORKER_COUNT = min(os.cpu_count() or 1, 16)
