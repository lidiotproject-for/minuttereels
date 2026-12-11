"""행 삽입 (수식·병합·행높이·그림 위치까지 함께 밀기).

openpyxl 의 insert_rows 는 수식 참조를 고치지 않으므로 직접 처리한다.
"""
from __future__ import annotations

import copy
import re

from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import CellRange

_REF = re.compile(r"^(?P<sheet>(?:'[^']+'|[^'!]+)!)?(?P<c1>\$?[A-Z]{1,3})(?P<r1>\$?\d+)(?::(?P<c2>\$?[A-Z]{1,3})(?P<r2>\$?\d+))?$")


def _shift_row_token(tok: str, idx: int, n: int) -> str:
    dollar = tok.startswith("$")
    r = int(tok.lstrip("$"))
    if r >= idx:
        r += n
    return ("$" if dollar else "") + str(r)


def _sheet_of(prefix: str | None, home: str) -> str:
    if not prefix:
        return home
    p = prefix[:-1]
    if p.startswith("'") and p.endswith("'"):
        p = p[1:-1].replace("''", "'")
    return p


def shift_formula(formula: str, home_sheet: str, target_sheet: str, idx: int, n: int) -> str:
    """target_sheet 의 idx 행부터 n 줄이 밀릴 때 수식 참조 고치기."""
    if not (isinstance(formula, str) and formula.startswith("=")):
        return formula
    try:
        tok = Tokenizer(formula)
    except Exception:
        return formula
    changed = False
    parts = []
    for t in tok.items:
        v = t.value
        if t.type == "OPERAND" and t.subtype == "RANGE":
            m = _REF.match(v)
            if m and _sheet_of(m.group("sheet"), home_sheet) == target_sheet:
                nv = (m.group("sheet") or "") + m.group("c1") + _shift_row_token(m.group("r1"), idx, n)
                if m.group("c2"):
                    nv += ":" + m.group("c2") + _shift_row_token(m.group("r2"), idx, n)
                if nv != v:
                    changed = True
                v = nv
        parts.append(v)
    if not changed:
        return formula
    return "=" + "".join(parts)


def insert_rows(wb, ws, idx: int, n: int, style_row: int | None = None):
    """ws 의 idx 행 앞에 n 줄 삽입. style_row(삽입 전 기준 행 번호)의 서식·수식을 새 줄에 복사."""
    if n <= 0:
        return
    target = ws.title
    # 1) 모든 시트의 수식 고치기
    for sh in wb.worksheets:
        for row in sh.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    c.value = shift_formula(c.value, sh.title, target, idx, n)
    # 이름 정의
    try:
        for name, dn in list(wb.defined_names.items()):
            if dn.attr_text and target in dn.attr_text:
                dn.attr_text = shift_formula("=" + dn.attr_text, "", target, idx, n)[1:]
    except Exception:
        pass

    # 2) 병합 범위 기억 후 해제
    merges = [CellRange(str(m)) for m in ws.merged_cells.ranges]
    for m in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(m))

    # 3) 행 높이 기억
    heights = {r: copy.copy(d) for r, d in ws.row_dimensions.items()}

    # 4) 셀 이동
    ws.insert_rows(idx, n)

    # 5) 병합 다시
    for m in merges:
        if m.min_row >= idx:
            m.shift(row_shift=n)
        elif m.max_row >= idx:
            m.expand(down=n)
        ws.merge_cells(m.coord)

    # 6) 행 높이 다시
    for r in list(ws.row_dimensions.keys()):
        if r >= idx:
            del ws.row_dimensions[r]
    for r, d in heights.items():
        nr = r + n if r >= idx else r
        d.index = nr
        ws.row_dimensions[nr] = d

    # 7) 그림 위치
    for img in getattr(ws, "_images", []):
        anc = getattr(img, "anchor", None)
        for part in ("_from", "to"):
            p = getattr(anc, part, None)
            if p is not None and hasattr(p, "row") and p.row >= idx - 1:
                p.row += n

    # 8) 조건부 서식 범위 (단순 이동)
    try:
        from openpyxl.formatting.formatting import ConditionalFormattingList
        old = ws.conditional_formatting
        new = ConditionalFormattingList()
        for cf in old:
            rngs = []
            for rg in str(cf.sqref).split():
                cr = CellRange(rg)
                if cr.min_row >= idx:
                    cr.shift(row_shift=n)
                elif cr.max_row >= idx:
                    cr.expand(down=n)
                rngs.append(cr.coord)
            for rule in cf.rules:
                new.add(" ".join(rngs), rule)
        ws.conditional_formatting = new
    except Exception:
        pass

    # 9) 새 줄에 기준 행 서식·수식 복사
    if style_row is not None:
        src = style_row + n if style_row >= idx else style_row
        for k in range(n):
            dst = idx + k
            copy_row(ws, src, dst)
            if src in ws.row_dimensions and ws.row_dimensions[src].height:
                ws.row_dimensions[dst].height = ws.row_dimensions[src].height


def copy_row(ws, src: int, dst: int, values: bool = False):
    """src 행의 서식과 수식(상대참조 이동)을 dst 행으로. values=True면 상수도 복사."""
    for col in range(1, ws.max_column + 1):
        s = ws.cell(src, col)
        d = ws.cell(dst, col)
        if s.has_style:
            d._style = copy.copy(s._style)
        v = s.value
        if isinstance(v, str) and v.startswith("="):
            try:
                d.value = Translator(v, origin=f"{get_column_letter(col)}{src}").translate_formula(f"{get_column_letter(col)}{dst}")
            except Exception:
                d.value = v
        elif values:
            d.value = v


class RowMap:
    """원래 행 번호 → 삽입 뒤 행 번호."""

    def __init__(self):
        self.ins: dict[str, list[tuple[int, int]]] = {}

    def add(self, sheet: str, idx: int, n: int):
        self.ins.setdefault(sheet, []).append((idx, n))

    def __call__(self, sheet: str, row: int) -> int:
        """삽입은 아래쪽부터 하므로, 원래 행보다 앞(작거나 같은 idx)의 삽입 합만큼 밀린다."""
        add = 0
        for idx, n in self.ins.get(sheet, []):
            if row >= idx:
                add += n
        return row + add
