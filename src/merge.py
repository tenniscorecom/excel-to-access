"""src/merge.py — Excel ごとの CSV を四半期ごとの CSV にまとめ、schema.ini を添える。

四半期どうしは別のファイルなので、全部の年度の四半期を同時に作る。
"""

import csv
import logging
from collections.abc import Iterator, Mapping, Sequence
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

from comken.core.columns import column_number
from comken.core.dates import date_in_name
from comken.core.files import atomic_write, delete_files
from comken.exceptions import ComkenError
from openpyxl.utils import get_column_letter

from src.constants import MONTHS_PER_CSV, WORKER_COUNT
from src.convert import CSV_ENCODING

logger = logging.getLogger(__name__)

# ファイル名に日付が無い Excel の行き先。捨てると件数が合わなくなるので残す
NO_DATE_NAME = "日付なし"
# Access の短いテキストに入る文字数と、1 つの表に置ける列数
ACCESS_TEXT_LENGTH = 255
ACCESS_MAX_COLUMNS = 255


def merge_csvs(
    years: Mapping[Path, Sequence[Path]],
    last_column: str,
    rename_columns: Mapping[str, str],
) -> dict[Path, int]:
    """年度のフォルダごとに四半期の CSV（``2025年04-06月.csv`` など）を作り、行数を返す。

    ``years`` は、年度のフォルダ → その年度の Excel ごとの CSV。
    どの四半期に入れるかは、Excel のファイル名の日付で決める。
    ``last_column`` より右の列は捨てる。``rename_columns`` は、列記号 → 付けたい名前。
    """
    csv_paths = [path for paths in years.values() for path in paths]
    # 「BK」のような列記号を、左から何番目の列かに直す
    renames = {column_number(letter): name for letter, name in rename_columns.items()}
    headers = _name_columns(csv_paths, last_column, renames)
    # 同じクエリがどの年度にも使えるよう、列は全部の年度でそろえる
    columns = _collect_columns(headers)
    if last_column and last_column not in columns:
        raise ComkenError(
            f"最後の列「{last_column}」がどの Excel にもありません。ある列: {columns}\n"
            "対処: src/constants.py の LAST_COLUMN を、Excel の見出しと同じ文字にしてください。"
        )
    if len(columns) > ACCESS_MAX_COLUMNS:
        raise ComkenError(
            f"列が {len(columns)} 個あります。Access で扱えるのは {ACCESS_MAX_COLUMNS} 列までです。"
        )
    _warn_no_date(csv_paths)

    # 出力する CSV → そこに入れる Excel ごとの CSV と、その見出し
    sources: dict[Path, dict[Path, list[str]]] = {}
    for year_folder, paths in years.items():
        # 前回だけあった期間の古い CSV まで Access が読まないよう、先に消す
        delete_files(year_folder.glob("*.csv"))
        for path in paths:
            output_path = year_folder / f"{_period_name(path)}.csv"
            sources.setdefault(output_path, {})[path] = headers[path]

    # 四半期 1 つを 1 本の Python に任せ、全部の四半期を同時に作る
    row_counts = dict.fromkeys(years, 0)
    long_columns: set[str] = set()
    with ProcessPoolExecutor(max_workers=WORKER_COUNT) as executor:
        jobs = {
            output_path: executor.submit(_merge_period, output_path, parts, columns)
            for output_path, parts in sources.items()
        }
        for output_path, job in jobs.items():
            row_count, period_long_columns = job.result()
            row_counts[output_path.parent] += row_count
            long_columns |= period_long_columns
            size_mb = output_path.stat().st_size // (1024 * 1024)
            logger.info(
                "%s %s: %d 行（%d MB）",
                output_path.parent.name,
                output_path.name,
                row_count,
                size_mb,
            )

    # schema.ini は、年度のフォルダごとに 1 つ置く
    for year_folder in years:
        csv_names = [path.name for path in sources if path.parent == year_folder]
        _write_schema(year_folder / "schema.ini", csv_names, columns, long_columns)
    return row_counts


def _merge_period(
    output_path: Path, parts: dict[Path, list[str]], columns: list[str]
) -> tuple[int, set[str]]:
    """四半期 1 つ分の CSV を書き、行数と、255 文字を超える値がある列を返す。"""
    row_count = 0
    long_columns: set[str] = set()
    with (
        atomic_write(output_path) as temp_path,
        temp_path.open("w", encoding=CSV_ENCODING, newline="") as file,
    ):
        writer = csv.writer(file)
        writer.writerow(columns)
        for path, names in parts.items():
            for row in _iter_rows(path, names, columns):
                writer.writerow(row)
                row_count += 1
                if max(map(len, row)) > ACCESS_TEXT_LENGTH:
                    long_columns.update(_long_columns(columns, row))
    return row_count, long_columns


def _warn_no_date(csv_paths: Sequence[Path]) -> None:
    names = [path.stem for path in csv_paths if _period_name(path) == NO_DATE_NAME]
    if names:
        logger.warning(
            "ファイル名に日付が無い Excel が %d 件あり、%s.csv に入れました: %s",
            len(names),
            NO_DATE_NAME,
            names,
        )


def _period_name(csv_path: Path) -> str:
    date = date_in_name(csv_path.name)
    if date is None:
        return NO_DATE_NAME
    # 例: 5 月 → 4〜6 月、1 月 → 1〜3 月
    first_month = date.month - (date.month - 1) % MONTHS_PER_CSV
    last_month = first_month + MONTHS_PER_CSV - 1
    if first_month == last_month:
        return f"{date.year}年{first_month:02}月"
    return f"{date.year}年{first_month:02}-{last_month:02}月"


def _read_header(csv_path: Path) -> list[str]:
    with csv_path.open(encoding=CSV_ENCODING, newline="") as file:
        return next(csv.reader(file))


def _name_columns(
    csv_paths: Sequence[Path], last_column: str, renames: dict[int, str]
) -> dict[Path, list[str]]:
    """CSV ごとに、付け替えと切り落としを済ませた見出しを返す。"""
    headers: dict[Path, list[str]] = {}
    # 付け替えた列の番号 → 元の見出し → その見出しだった Excel の名前（後でログに出す）
    old_names: dict[int, dict[str, list[str]]] = {number: {} for number in renames}
    errors = []
    for path in csv_paths:
        names: list[str] = []
        for number, header_name in enumerate(_read_header(path), start=1):
            name = header_name
            # 付け替える列は、元の見出しが何であっても、指定した名前にする
            if number in renames:
                name = renames[number]
                old_names[number].setdefault(header_name, []).append(path.stem)
            # 同じ見出しは、左から「金額」「金額_2」「金額_3」にする
            base_name, count = name, 1
            while name and name in names:
                count += 1
                name = f"{base_name}_{count}"
            names.append(name)
            # 最後に残す列まで来たら、その右は見ない
            if name == last_column:
                break
        # 残した範囲に見出しの無い列があると、Access の列名にできない
        blanks = [get_column_letter(number) for number, name in enumerate(names, 1) if not name]
        if blanks:
            errors.append(f"{path.stem}: {', '.join(blanks)} 列")
        headers[path] = names
    if errors:
        raise ComkenError(
            "見出しが空の列があります。\n"
            + "\n".join(errors)
            + "\n対処: src/constants.py の RENAME_COLUMNS で名前を付けるか、"
            "LAST_COLUMN でその列より左を最後にしてください。"
        )
    _report_renames(renames, old_names)
    return headers


def _report_renames(renames: dict[int, str], old_names: dict[int, dict[str, list[str]]]) -> None:
    """どの見出しを何に変えたかをログに出す。列記号の書き間違いに気づけるようにするため。"""
    for number, new_name in renames.items():
        letter = get_column_letter(number)
        excel_names = old_names[number]
        if not excel_names:
            raise ComkenError(
                f"RENAME_COLUMNS に書いた {letter} 列が、どの Excel にもありません。\n"
                "対処: 列記号を直すか、LAST_COLUMN より右の列なら、その行を消してください。"
            )
        logger.info("%s 列の見出し %s を「%s」に変えました", letter, list(excel_names), new_name)
        # 元の見出しが 1 種類でなければ、列のずれた Excel が混ざっているかもしれない
        if len(excel_names) > 1:
            details = [
                f"「{old_name}」{len(names)} 件（{names[0]} など）"
                for old_name, names in excel_names.items()
            ]
            logger.warning(
                "%s 列の元の見出しが、Excel によって違います: %s。"
                "列がずれた Excel が無いか確かめてください",
                letter,
                "、".join(details),
            )


def _collect_columns(headers: dict[Path, list[str]]) -> list[str]:
    """全部の Excel の見出しを集める。途中から出てきた列は右端に足す。"""
    # 見出し → その見出しがある Excel の名前。初めて出た順に並ぶ
    excel_names: dict[str, list[str]] = {}
    for path, names in headers.items():
        for column in names:
            excel_names.setdefault(column, []).append(path.stem)
    # 見出しの名前が変わると 2 つの列に分かれるので、一部の Excel にしか無い列を知らせる
    for column, names in excel_names.items():
        if len(names) < len(headers):
            logger.warning(
                "列「%s」があるのは %d 件中 %d 件の Excel だけです（%s から %s まで）。"
                "無い Excel の行は空欄にしました",
                column,
                len(headers),
                len(names),
                names[0],
                names[-1],
            )
    return list(excel_names)


def _iter_rows(path: Path, names: list[str], columns: list[str]) -> Iterator[list[str]]:
    # 列の並びや数が違う Excel もあるので、見出しの名前で合わせる
    order = [names.index(column) if column in names else None for column in columns]
    with path.open(encoding=CSV_ENCODING, newline="") as file:
        reader = csv.reader(file)
        next(reader)
        for row in reader:
            kept = ["" if index is None else row[index] for index in order]
            # 切り落とした列にしか値が無い行は、明細ではないので除く
            if any(kept):
                yield kept


def _long_columns(columns: list[str], row: list[str]) -> list[str]:
    return [
        column
        for column, value in zip(columns, row, strict=True)
        if len(value) > ACCESS_TEXT_LENGTH
    ]


def _write_schema(path: Path, names: list[str], columns: list[str], long_columns: set[str]) -> None:
    """Access に列の型を伝える schema.ini を書く。

    これが無いと Access は先頭の行だけを見て型を決め、数値に見えた列の「A03」や「1,500」を
    エラーも出さずに空欄にする。全部の列を文字として渡し、数値・日付への変換はクエリでする。
    """
    lines: list[str] = []
    for name in names:
        lines += [f"[{name}]", "ColNameHeader=True", "Format=CSVDelimited", "CharacterSet=65001"]
        for number, column in enumerate(columns, start=1):
            column_type = "Memo" if column in long_columns else f"Text Width {ACCESS_TEXT_LENGTH}"
            lines.append(f'Col{number}="{column}" {column_type}')
    # schema.ini は Windows の文字コードで読まれる（CSV 本体の UTF-8 とは別）
    path.write_text("\n".join(lines) + "\n", encoding="cp932")
