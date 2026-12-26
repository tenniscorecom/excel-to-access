"""
main.py — エントリポイント

このプロジェクトの入口。`実行.bat` か `python main.py` で実行する。

引数で工程を分けられる（`python main.py load` / `report`）。引数を省略すると
2 つとも動かす（今まで通り）。

処理の本体は src/ 以下に書き、ここでは「実行 → エラーの受け止め」だけを行う。
社内 RPA 基盤から動かす場合は、下の「社内 RPA 基盤から実行する場合」を参照。
"""

import argparse
import logging
import sys

from comken import comken_logger, debug, dry_run
from comken.exceptions import ComkenError, ConfigCreatedError

from src import run

logger = logging.getLogger(__name__)


def main(step: str | None = None) -> None:
    """プロジェクト処理の入口。

    ``step`` に工程の名前（load / report）を渡すと、その工程だけ動かす。
    RPA 基盤から呼ばれる関数を薄く保ち、業務処理を ``src/run.py`` に分離する。
    こうするとテンプレートの起動方法と業務コードの責務が混ざらない。
    """
    # 設定の読み取りも処理も src/run.py に書く。ここは呼ぶだけにしておく
    if step is None:
        # 工程の指定が無ければ、2 つを順に動かす（今まで通り）
        run.run()
    else:
        run.STEPS[step]()


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """コマンドライン引数を読む。工程の指定が無ければ ``step`` は None になる。

    RPA 基盤から動かすときは工程を直接渡すため、ここは単体で動かすときだけ使う。
    """
    parser = argparse.ArgumentParser(
        description="Excel → SQLite（明細）→ 集計（Excel）の処理",
    )
    parser.add_argument(
        "step",
        nargs="?",
        choices=list(run.STEPS),
        metavar="工程",
        # argparse は説明の改行を潰すので、1 行に続けて書く
        help=(
            "動かす工程。load=Excel を SQLite（表「明細」）に入れる、"
            "report=対象日ごとの全件を集計して集計の Excel にする。"
            "工程を書かないときは、2 つを順に動かす"
        ),
    )
    return parser.parse_args(argv)


if __name__ == "__main__":
    # ━━ 動かし方はここで決める（config.ini・起動の引数では選ばない。コードを見れば分かるように）━━
    # debug(False)   … debug() にすると、DEBUG のログも画面とファイルに出す
    # dry_run(False) … dry_run() にすると、書き込み・削除をしない（試すとき）
    #
    # debug はログの準備より先に入る（準備のときに、出す細かさが決まる）。
    # dry_run はログの準備より後に入る（「dry-run で動かしています」をログに残すため）
    with debug(False):
        # 単体で動かすので、ログの出力先をここで用意する（コンソールと logs/local-YYYY-MM-DD.log）。
        comken_logger.setup_local_logging()
        try:
            with dry_run(False):
                # 引数は単体で動かすときだけ読む（RPA 基盤の引数とぶつかると止まるため）
                main(parse_args().step)
        except ConfigCreatedError as e:
            # 初回実行（config.ini が example から作られた直後）は、案内だけ出して
            # 終了コード 1 で止まる。トレースバックは出さない（正常な手順なので）。
            logger.warning("%s", e)
            sys.exit(1)
        except ComkenError as e:
            # comken のエラーはメッセージに対処法が入っている（docs/ERRORS.md も参照）
            logger.error("処理を中断しました: %s", e)
            raise
        except Exception:
            logger.exception("予期しないエラーが発生しました")
        raise

# ── 社内 RPA 基盤から実行する場合 ─────────────────────────────────────────────
# **実行.bat を使っても、`python <このフォルダ>\main.py` を直接呼んでもよい。**
# どちらの経路でも `PYTHONPATH` は PC の環境変数から読む（launch.bat は設定しない）。
# comken はその `PYTHONPATH` に載っているため、基盤側で何か指定する必要はない。
# `実行.bat` は終了コードをそのまま返すので、基盤はそれで成否を判断できる
# （`pause` を入れないのは、無人実行で止まらないようにするため）。
# カレントは C:\ など別の場所になるが、config.ini・logs はこのフォルダを基準に
# 探すので、そのままで動く（comken の project_dir() がその役目）。
#
# 上の `setup_local_logging()` と `main()` の2行を、次の形に差し替える。
# 基盤が設定の初期化・時間計測・ログ設定をしてから main を呼ぶので、
# setup_local_logging() は呼ばない（基盤のログと二重設定になるため）。
#
# dry-run / debug は、上と同じく `with dry_run(...)` / `with debug(...)` で決める
# （プロセス全体への setter は用意していない）。
#
# 1 つの工程だけ動かしたいときは、工程の名前を `main("load")` のように渡す
# （`main()` は 2 つを順に動かす）。RPA 基盤の引数と argparse がぶつかると
# 止まるため、RPA からは工程を直接渡す形にする。
#
#     from comken.run import backoffice   # イントラネットのツールなら intranet に変える
#
#     PROJECT_NAME = "excel-to-access"   # 基盤へ渡す名前。ログの識別に使われる
#
#     if __name__ == "__main__":
#         try:
#             backoffice(main, PROJECT_NAME)          # 全部動かす
#             backoffice(lambda: main("load"), PROJECT_NAME)   # SQLite に入れるだけ動かす
#         except ConfigCreatedError as e:
#             logger.warning("%s", e)
#             sys.exit(1)
#         except ComkenError as e:
#             logger.error("処理を中断しました: %s", e)
#             raise
