"""src/merge.py — Excel ごとの CSV を四半期ごとの CSV にまとめ、schema.ini を添える。

四半期どうしは別のファイルなので、全部の年度の四半期を同時に作る。
"""

import csv
import logging
from collections.abc import Iterator, Mapping, Sequence
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

from comken.core.dates import date_in_name
from comken.core.files import atomic_write, delete_files
from comken.exceptions import ComkenError
from openpyxl.utils import get_column_letter

from src.constants import MONTHS_PER_CSV, WORKER_COUNT
from src.convert import CSV_ENCODING, read_header
from src.sheet import normalize_name

logger = logging.getLogger(__name__)

# ファイル名に日付が無い Excel の行き先。捨てると件数が合わなくなるので残す
NO_DATE_NAME = "日付なし"
# Access の短いテキストに入る文字数と、1 つの表に置ける列数
ACCESS_TEXT_LENGTH = 255
ACCESS_MAX_COLUMNS = 255


def merge_csvs(
    years: Mapping[Path, Sequence[Path]], rename_columns: Mapping[str, str | list[str]]
) -> dict[Path, int]:
    """年度のフォルダごとに四半期の CSV（``2025年04-06月.csv`` など）を作り、行数を返す。

    ``years`` は、年度のフォルダ → その年度の Excel ごとの CSV。
    どの四半期に入れるかは、Excel のファイル名の日付で決める。
    ``rename_columns`` は、今の見出し → 付けたい名前（同じ見出しが何個もあれば、左から順に並べる）。
    """
    csv_paths = [path for paths in years.values() for path in paths]
    old_headers = {path: read_header(path) for path in csv_paths}
    _report_last_columns(old_headers)
    # 付け替えた後の名前を、次の行の付け替えで探さないよう、元の見出しとは別に持つ
    headers = {path: list(names) for path, names in old_headers.items()}
    for old_name, new_names in rename_columns.items():
        # 1 つだけのときも、1 個の並びとして同じように扱う
        new_names = [new_names] if isinstance(new_names, str) else new_names
        _rename(headers, old_headers, old_name, new_names)
    headers = {path: _number_same_names(names) for path, names in headers.items()}
    _check_blank_names(headers)
    # 同じクエリがどの年度にも使えるよう、列は全部の年度でそろえる
    columns = _collect_columns(headers)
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


def _report_last_columns(headers: dict[Path, list[str]]) -> None:
    """どの列まで読んだかをログに出す。"""
    # 最後の列の記号 → そこまで読んだ Excel の名前
    excel_names: dict[str, list[str]] = {}
    for path, names in headers.items():
        excel_names.setdefault(get_column_letter(len(names)), []).append(path.stem)
    for letter, names in excel_names.items():
        logger.info("%s 列まで読んだ Excel: %d 件（%s など）", letter, len(names), names[0])


def _rename(
    headers: dict[Path, list[str]],
    old_headers: dict[Path, list[str]],
    old_name: str,
    new_names: list[str],
) -> None:
    """元の見出しが ``old_name`` の列を、左から順に ``new_names`` の名前にする。"""
    # 見出しの数が合わなかった Excel の名前と、その数
    mismatched: list[str] = []
    renamed_count = 0
    for path, names in old_headers.items():
        positions = [
            index
            for index, name in enumerate(names)
            if normalize_name(name) == normalize_name(old_name)
        ]
        if len(positions) == len(new_names):
            for index, new_name in zip(positions, new_names, strict=True):
                headers[path][index] = new_name
            renamed_count += 1
        elif positions:
            mismatched.append(f"{path.stem}（{len(positions)} 個）")
    if not renamed_count and not mismatched:
        raise ComkenError(
            f"RENAME_COLUMNS に書いた見出し「{old_name}」が、どの Excel にもありません。\n"
            "対処: src/constants.py の RENAME_COLUMNS を、Excel の見出しと同じ文字にしてください。"
        )
    logger.info("見出し「%s」を %s に変えた Excel: %d 件", old_name, new_names, renamed_count)
    if mismatched:
        # 1 個しか無いときに左から当てはめると、日付の列に「判定」と付けてしまうことがある
        logger.warning(
            "見出し「%s」が %d 個ではない Excel が %d 件あり、付け替えませんでした: %s",
            old_name,
            len(new_names),
            len(mismatched),
            "、".join(mismatched),
        )


def _number_same_names(old_names: list[str]) -> list[str]:
    """同じ見出しを、左から「金額」「金額_2」「金額_3」にする。"""
    names: list[str] = []
    for old_name in old_names:
        name, count = old_name, 1
        while name and name in names:
            count += 1
            name = f"{old_name}_{count}"
        names.append(name)
    return names


def _check_blank_names(headers: dict[Path, list[str]]) -> None:
    # 見出しの無い列は、Access の列名にできない
    errors = []
    for path, names in headers.items():
        blanks = [get_column_letter(number) for number, name in enumerate(names, 1) if not name]
        if blanks:
            errors.append(f"{path.stem}: {', '.join(blanks)} 列")
    if errors:
        raise ComkenError(
            "見出しが空の列があります。\n"
            + "\n".join(errors)
            + '\n対処: src/constants.py の RENAME_COLUMNS に、\'"": "付けたい名前"\' のように'
            "書いて名前を付けてください。"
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
