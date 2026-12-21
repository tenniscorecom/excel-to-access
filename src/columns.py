"""src/columns.py — Excel の見出しを、表で使える名前にする。

見出しの付け替え（RENAME_COLUMNS）・同じ名前の番号付け・検査は、1 つの Excel ごとに当てる。
表「明細」が先頭に使う列の名前の扱いは、ここにまとめる（Excel の見出しと重複させないため）。
"""

import logging
from collections.abc import Mapping, Sequence

from comken.exceptions import ComkenError
from openpyxl.utils import get_column_letter

from src.sheet import normalize_name

logger = logging.getLogger(__name__)

# 表「明細」が先頭に使う列。Excel の見出しと重複すると表の列がぶつかってしまう
YEAR_COLUMN = "年度"
FIRST_DAY_COLUMN = "初日"
LAST_DAY_COLUMN = "終了日"
FIRST_EXCEL_COLUMN = "初出のExcel"
ROW_FINGERPRINT_COLUMN = "行の指紋"
FIXED_COLUMNS = (
    YEAR_COLUMN,
    FIRST_DAY_COLUMN,
    LAST_DAY_COLUMN,
    FIRST_EXCEL_COLUMN,
    ROW_FINGERPRINT_COLUMN,
)


def prepare_header(
    header: Sequence[str],
    rename_columns: Mapping[str, str | list[str]],
    source_name: str,
) -> tuple[list[str], list[str]]:
    """Excel 1 個の見出しを、付け替え・番号付け・検査まで終えた名前にする。

    戻り値は（表に使う列名、付け替えられた元の見出し）。
    付け替えられなかった見出しは、呼び出し側で年度ごとに確かめる。
    """
    names, renamed = _rename(header, rename_columns, source_name)
    names = _number_same_names(names)
    _check_blank_names(names, source_name)
    _check_fixed_names(names, source_name)
    return names, renamed


def _rename(
    header: Sequence[str],
    rename_columns: Mapping[str, str | list[str]],
    source_name: str,
) -> tuple[list[str], list[str]]:
    """元の見出しが ``old_name`` の列を、左から順に ``new_names`` の名前にする。"""
    names = list(header)
    # 付け替えた後の名前で次の付け替えを探さないよう、元の見出しは別に持つ
    original = list(header)
    renamed: list[str] = []
    for old_name, new_names in rename_columns.items():
        wanted = [new_names] if isinstance(new_names, str) else list(new_names)
        positions = [
            index
            for index, name in enumerate(original)
            if normalize_name(name) == normalize_name(old_name)
        ]
        if len(positions) == len(wanted):
            for index, new_name in zip(positions, wanted, strict=True):
                names[index] = new_name
            renamed.append(old_name)
        elif positions:
            # 1 個しか無いときに左から当てはめると、日付の列に「判定」と付けてしまうことがある
            logger.warning(
                "見出し「%s」が %d 個ではない Excel があり、付け替えませんでした: %s",
                old_name,
                len(wanted),
                source_name,
            )
    return names, renamed


def _number_same_names(old_names: Sequence[str]) -> list[str]:
    """同じ見出しを、左から「金額」「金額_2」「金額_3」にする。"""
    names: list[str] = []
    for old_name in old_names:
        name, count = old_name, 1
        while name and name in names:
            count += 1
            name = f"{old_name}_{count}"
        names.append(name)
    return names


def _check_blank_names(names: Sequence[str], source_name: str) -> None:
    """見出しの無い列は、列名にならない。"""
    blanks = [get_column_letter(number) for number, name in enumerate(names, 1) if not name]
    if not blanks:
        return
    raise ComkenError(
        "見出しが空の列があります。\n"
        f"{source_name}: {', '.join(blanks)} 列\n"
        '対処: src/constants.py の RENAME_COLUMNS に、\'"": "付けたい名前"\' のように'
        "書いて名前を付けてください。"
    )


def _check_fixed_names(names: Sequence[str], source_name: str) -> None:
    """先頭に足す列と同じ見出しがあると、表の列が重複してしまう。"""
    found = [name for name in FIXED_COLUMNS if name in names]
    if not found:
        return
    raise ComkenError(
        f"{source_name} の見出しに {found} があります。\n"
        "対処: src/constants.py の RENAME_COLUMNS で、名前を変えてください。"
    )
