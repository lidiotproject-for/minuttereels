"""공통 도구: 글자 정리, 간단한 수식 계산."""
from __future__ import annotations

import re

from openpyxl.utils import get_column_letter, column_index_from_string  # noqa: F401


def norm(text) -> str:
    """비교용 글자: 공백·콜론 제거, 대문자."""
    if text is None:
        return ""
    s = str(text)
    s = re.sub(r"[\s:：]+", "", s)
    return s.upper()


def is_formula(v) -> bool:
    return isinstance(v, str) and v.startswith("=")


def is_number(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


_ARITH_OK = re.compile(r"^[0-9.+\-*/() ]+$")


def eval_simple(v):
    """'=54*0.9144*254', '=SUM(58*254*0.9144)' 같은 숫자만 있는 수식 계산. 못 하면 None."""
    if is_number(v):
        return float(v)
    if not is_formula(v):
        try:
            return float(str(v).replace(",", ""))
        except (TypeError, ValueError):
            return None
    expr = v[1:].strip()
    m = re.fullmatch(r"SUM\((.*)\)", expr, flags=re.I)
    if m:
        expr = m.group(1)
    if not _ARITH_OK.match(expr):
        return None
    try:
        return float(eval(expr, {"__builtins__": {}}, {}))  # 숫자·사칙연산만 통과
    except Exception:
        return None


def merged_top_left(ws, row: int, col: int):
    """병합 셀이면 (병합 시작 행, 열, 끝 열) 반환."""
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return rng.min_row, rng.min_col, rng.max_col, rng.max_row
    return row, col, col, row


def cell_text(ws, row: int, col: int) -> str:
    """병합된 범위의 값까지 고려해 셀 글자를 돌려준다."""
    r, c, _, _ = merged_top_left(ws, row, col)
    v = ws.cell(r, c).value
    return "" if v is None else str(v)


def to_float(v):
    if is_number(v):
        return float(v)
    try:
        return float(str(v).strip())
    except (TypeError, ValueError):
        return None
