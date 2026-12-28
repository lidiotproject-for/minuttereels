"""브랜드 원가서 양식 구조 자동 인식.

양식마다 열 위치가 달라도 머리글 글자(품목·단가·NET·소요량, 사용 부위·싸이즈·세부명)를
찾아 구조를 읽는다. 브랜드별로 꼭 필요한 예외만 profiles.py 에 둔다.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils import column_index_from_string, get_column_letter

from . import rules
from .util import cell_text, is_formula, is_number, norm

REF_RE = re.compile(r"^(?:(?:'([^']+)'|([^'!]+))!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$")


def parse_refs(formula: str):
    """수식 안의 셀 참조 목록: (시트 또는 None, 열번호, 행번호, 끝열, 끝행)."""
    out = []
    if not is_formula(formula):
        return out
    try:
        tok = Tokenizer(formula)
    except Exception:
        return out
    for t in tok.items:
        if t.type == "OPERAND" and t.subtype == "RANGE":
            m = REF_RE.match(t.value)
            if not m:
                continue
            sheet = m.group(1) or m.group(2)
            c1, r1 = column_index_from_string(m.group(3)), int(m.group(4))
            c2 = column_index_from_string(m.group(5)) if m.group(5) else c1
            r2 = int(m.group(6)) if m.group(6) else r1
            out.append((sheet, c1, r1, c2, r2))
    return out


# ---------------------------------------------------------------------------
# 요척 블록
# ---------------------------------------------------------------------------
@dataclass
class YieldBlock:
    sheet: str
    layout: str            # 'part' (사용 부위) / 'size' (싸이즈) / 'detail' (세부명)
    title: str
    header_row: int
    data_start: int
    data_end: int          # 데이터를 넣을 수 있는 마지막 행
    subtotal_row: int
    region_end: int        # 다음 블록 직전 행 (연결 수식 찾기용)
    name_col: int
    w_col: int
    h_col: int
    qty_col: int
    unit_hint: str = ""    # SF / YD
    kind: str = ""
    key: rules.MatKey | None = None
    linked_rows: list[int] = field(default_factory=list)   # 원가서에서 이 블록을 끌어 쓰는 행

    @property
    def capacity(self) -> int:
        return self.data_end - self.data_start + 1

    def describe(self) -> str:
        return f"{self.sheet}!{self.header_row}행 '{self.title or '(제목없음)'}' [{self.kind}] {self.capacity}칸"


def _row_texts(ws, row, c1=1, c2=None):
    c2 = c2 or min(ws.max_column, 30)
    return {c: norm(ws.cell(row, c).value) for c in range(c1, c2 + 1) if ws.cell(row, c).value is not None}


def _find_col(texts: dict, *cands, exact=False):
    for c, t in sorted(texts.items()):
        for k in cands:
            if (t == k) if exact else (k in t):
                return c
    return None


def find_yield_blocks(ws) -> list[YieldBlock]:
    blocks: list[YieldBlock] = []
    max_row = ws.max_row
    for r in range(1, max_row + 1):
        texts = _row_texts(ws, r)
        if not texts:
            continue
        part_c = _find_col(texts, "사용부위", exact=True)
        size_c = _find_col(texts, "싸이즈", "사이즈", exact=True)
        det_c = _find_col(texts, "세부명", exact=True)
        nxt = _row_texts(ws, r + 1)
        if part_c:
            w = _find_col(nxt, "가로")
            h = _find_col(nxt, "세로")
            q = _find_col(texts, "PCS", exact=True)
            if not (w and h and q):
                continue
            title = ""
            for c in range(part_c, part_c + 8):
                v = ws.cell(r - 1, c).value
                if v and "사전요척" not in norm(v) and not is_number(v):
                    title = str(v).strip()
            hdr = " ".join(texts.values()) + " ".join(nxt.values())
            unit = "YD" if ("Y/D" in hdr or "야드" in hdr) else "SF"
            blocks.append(YieldBlock(ws.title, "part", title, r, r + 2, 0, 0, 0, part_c, w, h, q, unit))
        elif size_c and size_c > 1 and not det_c:
            w = _find_col(nxt, "가로")
            h = _find_col(nxt, "세로")
            q = _find_col(texts, "PCS", exact=True)
            if not (w and h and q):
                continue
            title = str(ws.cell(r, size_c - 1).value or "").strip()
            blocks.append(YieldBlock(ws.title, "size", title, r, r + 2, 0, 0, 0, size_c - 1, w, h, q, "YD"))
        elif det_c:
            w = _find_col(texts, "가로")
            h = _find_col(texts, "세로")
            q = _find_col(texts, "수량")
            if not (w and h and q):
                continue
            title = str(ws.cell(r - 1, det_c).value or "").strip()
            blocks.append(YieldBlock(ws.title, "detail", title, r, r + 1, 0, 0, 0, det_c, w, h, q, ""))

    # 끝 행 찾기
    for i, b in enumerate(blocks):
        limit = blocks[i + 1].header_row - (2 if blocks[i + 1].layout != "size" else 1) if i + 1 < len(blocks) else max_row
        if b.layout == "detail" and i + 1 < len(blocks):
            limit = blocks[i + 1].header_row - 2
        sub = None
        for r in range(b.data_start, limit + 1):
            for c in range(max(1, b.name_col - 1), b.qty_col + 4):
                if norm(ws.cell(r, c).value) in ("소계", "합계"):
                    sub = r
                    break
            if sub:
                break
        b.subtotal_row = sub or limit
        b.data_end = (sub - 1) if sub else limit
        b.region_end = limit
        # 'detail' 양식(요척 시트)은 소계 위 빈 줄까지 데이터 칸으로 쓸 수 있음
        if b.layout == "detail":
            # 나누는 값: 소계 다음 행의 수 (예: E31=929)
            for rr in range(b.subtotal_row, min(b.subtotal_row + 3, max_row) + 1):
                for c in range(b.name_col, b.qty_col + 3):
                    v = ws.cell(rr, c).value
                    if is_number(v) and v > 100:
                        b.unit_hint = "SF" if abs(v - 929) < 1 else "YD"
    return blocks


# ---------------------------------------------------------------------------
# 원가서 표
# ---------------------------------------------------------------------------
SECTION_STOP = ("총계", "합계", "공임", "노무비", "임가공", "외주가공", "마진", "생산원가")


@dataclass
class CostRow:
    row: int
    section: str        # raw / sub / consumable
    label: str          # B열 등 구분 글자 (원판, 트림, 지퍼, 장식 …)
    name: str
    qty_input: tuple | None = None     # ('cell', col) 또는 ('link', sheet, row, col)
    loss_col: int | None = None
    category: str = ""   # raw / lining / fabric / reinforcement / accessory / consumable / empty
    group: str = ""      # zipper / hardware / webbing (부자재 묶음)
    key: rules.MatKey | None = None


@dataclass
class CostSheet:
    sheet: str
    header_row: int
    header_end: int
    cols: dict
    rows: list[CostRow]
    first_row: int
    last_row: int
    header_cells: dict = field(default_factory=dict)   # 품번/샘플/품명/작성일 → (row, col)


def _section_of(text: str) -> str | None:
    t = norm(text)
    if not t:
        return None
    if "소모재" in t or "기본자재" in t:
        return "consumable"
    if "원자재" in t and "부" not in t:
        return "raw"
    if "부자재" in t or "구매자재" in t or "업체구매" in t:
        return "sub"
    return None


def find_cost_header(ws):
    for r in range(1, min(ws.max_row, 40) + 1):
        texts = _row_texts(ws, r)
        if not texts:
            continue
        name_c = _find_col(texts, "품목", "내용", exact=True)
        if name_c and _find_col(texts, "단가") is None:
            # 단가가 아래 행에 있는 다단 머리글 (APC)
            t2 = _row_texts(ws, r + 1)
            if _find_col(t2, "단가") is None:
                continue
        if name_c:
            return r, name_c
    return None, None


def analyse_cost_sheet(ws) -> CostSheet | None:
    hr, name_c = find_cost_header(ws)
    if not hr:
        return None
    # 데이터 첫 행: A열(병합 시작)이나 품목 칸에 글자가 있고 머리글 글자가 아닌 행
    from .util import merged_top_left
    header_end = hr
    for rr in range(hr + 1, hr + 4):
        a_start = merged_top_left(ws, rr, 1)[0] == rr and ws.cell(rr, 1).value
        n_start = merged_top_left(ws, rr, name_c)[0] == rr and ws.cell(rr, name_c).value
        hdrish = any(k in norm(ws.cell(rr, c).value) for c in range(1, min(ws.max_column, 30) + 1)
                     if ws.cell(rr, c).value is not None and not is_formula(ws.cell(rr, c).value) and not is_number(ws.cell(rr, c).value)
                     for k in ("단가", "규격", "LOSS", "요척", "YD(KG)"))
        if (a_start or n_start) and not hdrish:
            break
        header_end = rr
    combined: dict[int, str] = {}
    for rr in range(hr, header_end + 1):
        for c, t in _row_texts(ws, rr).items():
            combined[c] = combined.get(c, "") + "|" + t

    def col_of(*keys, exclude=()):
        for c in sorted(combined):
            t = combined[c]
            if any(k in t for k in keys) and not any(x in t for x in exclude):
                return c
        return None

    cols = {
        "name": name_c,
        "vendor": col_of("자재업체", "|업체", exclude=("생산업체",)),
        "color": col_of("컬러", "색상"),
        "spec": col_of("규격"),
        "unit": col_of("단위"),
        "qty": col_of("|NET", "소요량", "요척(중량)"),
        "net": col_of("요척(NET)"),
        "loss": col_of("LOSS"),
        "price": col_of("단가"),
        "amount": col_of("금액"),
        "note": col_of("비고"),
        "supply": col_of("수급"),          # LF 계열 '자재수급여부' → 중국 / 한국 / 본사공급
    }
    # APC 처럼 업체가 규격 칸 왼쪽(C) 에 있는 경우 대비: 이미 찾음. 단위가 없으면 규격 칸 사용.
    if cols["vendor"] and cols["vendor"] > (cols["price"] or 99) + 4:
        pass

    rows: list[CostRow] = []
    section = None
    first = header_end + 1
    last = first
    for r in range(first, ws.max_row + 1):
        a_txt = cell_text(ws, r, 1)
        if any(s in norm(a_txt) for s in SECTION_STOP) and "소계" not in norm(a_txt):
            last = r - 1
            break
        sec = _section_of(a_txt)
        if sec:
            section = sec
        last = r
        name = ws.cell(r, name_c).value
        label = ""
        for c in range(2, name_c):
            t = cell_text(ws, r, c).strip()
            if t:
                label = t
        if "소계" in norm(name) or "소계" in norm(a_txt) or "소계" in norm(label):
            if section == "raw":
                section = "sub"   # 원자재 소계 다음은 부자재 (구분 글자가 없는 양식 대비)
            continue
        if section is None:
            section = "raw"
        cr = CostRow(r, section, label, str(name).strip() if name else "")
        _resolve_qty(ws, cr, cols)
        rows.append(cr)
    cs = CostSheet(ws.title, hr, header_end, cols, rows, first, last)
    _classify_rows(cs, ws)
    return cs


def _resolve_qty(ws, cr: CostRow, cols):
    qc = cols.get("qty")
    if not qc:
        return
    col, depth = qc, 0
    loss = cols.get("loss") if cols.get("loss") and cols["loss"] < (cols.get("price") or 99) else None
    while depth < 4:
        v = ws.cell(cr.row, col).value
        if is_formula(v):
            refs = parse_refs(v)
            ext = [x for x in refs if x[0] and x[0] != ws.title]
            if ext:
                s, c1, r1, _, r2 = ext[0]
                cr.qty_input = ("link", s, r2, c1)
                cr.loss_col = loss
                return
            same = sorted({x[1] for x in refs if x[2] == cr.row and x[1] != col})
            if not same:
                cr.qty_input = None    # 다른 행 참조 등 → 손대지 않음
                return
            if len(same) >= 2:
                loss = same[1]
            col = same[0]
            depth += 1
            continue
        cr.qty_input = ("cell", col)
        cr.loss_col = loss
        return


def _classify_rows(cs: CostSheet, ws=None):
    for r in cs.rows:
        text = f"{r.label} {r.name}"
        extra = ""
        if ws is not None:
            for k in ("color", "spec"):
                if cs.cols.get(k):
                    extra += " " + str(ws.cell(r.row, cs.cols[k]).value or "")
        key = rules.material_key(r.name) if r.name else None
        if key is not None and extra.strip():
            k2 = rules.material_key(r.name + extra)
            if k2 is not None and k2.kind == key.kind:
                key = rules.MatKey(key.kind, key.spec or k2.spec, key.special or k2.special)
        lining_word = rules.has_any(text, rules.LINING_WORDS)
        if key is not None and lining_word and "안감" not in text:
            lining_word = False            # 예: '420보강우라' → 보강재
        if not r.name and r.section != "raw":
            r.category = "empty"
        elif r.qty_input and r.qty_input[0] == "link":
            if key is not None and not lining_word:
                r.category, r.key = "reinforcement", key
            else:
                r.category = "lining" if lining_word else "raw"
        elif lining_word:
            r.category = "lining"
        elif r.section == "raw":
            r.category = "raw"
        elif key is not None and not rules.is_consumable(r.name):
            r.category = "reinforcement"
            r.key = key
        elif rules.is_consumable(r.name) or r.section == "consumable":
            r.category = "consumable"
        else:
            r.category = "accessory"
        if r.category in ("accessory", "empty"):
            lab = norm(r.label)
            if "지퍼" in lab:
                r.group = "zipper"
            elif "장식" in lab:
                r.group = "hardware"
            elif "웨빙" in lab or "기타" in lab:
                r.group = "webbing"
            else:
                r.group = ""


# ---------------------------------------------------------------------------
# 머리 정보 칸 (품번·샘플#·품명·작성일)
# ---------------------------------------------------------------------------
HEADER_LABELS = {
    "style": ["스타일#", "품번", "DESIGNNO#"],
    "sample": ["샘플#"],
    "name": ["품명", "제품명", "그룹명"],
    "date": ["작성일", "견적일자"],
    "season": ["시즌"],
}


def find_header_cells(ws, stop_row: int) -> dict:
    found = {}
    label_cells = []
    for r in range(1, stop_row):
        for c in range(1, min(ws.max_column, 20) + 1):
            t = norm(ws.cell(r, c).value)
            if not t or is_number(ws.cell(r, c).value):
                continue
            for field_, labs in HEADER_LABELS.items():
                if field_ in found:
                    continue
                if any(t.startswith(norm(l)) and len(t) <= len(norm(l)) + 2 for l in labs):
                    label_cells.append((field_, r, c))
    # 값 칸: 라벨 병합 범위 바로 오른쪽부터 3칸 중 기존 값이 있는 칸, 없으면 바로 오른쪽
    from .util import merged_top_left
    for field_, r, c in label_cells:
        if field_ in found:
            continue
        _, _, end_c, _ = merged_top_left(ws, r, c)
        target = None
        for k in range(1, 4):
            cc = end_c + k
            v = ws.cell(r, cc).value
            tl = merged_top_left(ws, r, cc)
            if (tl[0], tl[1]) != (r, cc):
                continue  # 병합 안쪽 칸
            if v is not None and str(v).strip():
                if any(norm(v).startswith(norm(l)) for labs in HEADER_LABELS.values() for l in labs):
                    break  # 다른 라벨을 만남
                target = cc
                break
        if target is None:
            # 같은 열에 있는 다른 라벨들의 값 열을 따라감 (예: C열)
            target = end_c + 1
            for _f, r2, c2 in label_cells:
                if c2 == c and r2 != r and merged_top_left(ws, r2, c2)[2] == end_c:
                    for k in range(1, 4):
                        v2 = ws.cell(r2, merged_top_left(ws, r2, c2)[2] + k).value
                        if v2 not in (None, "") and not any(norm(v2).startswith(norm(l)) for labs in HEADER_LABELS.values() for l in labs):
                            target = merged_top_left(ws, r2, c2)[2] + k
                            break
                    if target != end_c + 1:
                        break
        found[field_] = (r, target)
    return found


# ---------------------------------------------------------------------------
# 양식 전체
# ---------------------------------------------------------------------------
@dataclass
class TemplateInfo:
    cost_sheets: dict          # 시트명 → CostSheet
    blocks: list[YieldBlock]


def analyse(wb) -> TemplateInfo:
    cost = {}
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        cs = analyse_cost_sheet(ws)
        if cs and cs.rows:
            cs.header_cells = find_header_cells(ws, cs.header_row)
            cost[ws.title] = cs
    blocks = []
    for ws in wb.worksheets:
        if ws.sheet_state != "visible" or ws.title in cost:
            continue
        blocks.extend(find_yield_blocks(ws))
    return TemplateInfo(cost, blocks)


def link_blocks(info: TemplateInfo, cs: CostSheet):
    """원가서 행 ↔ 요척 블록 연결, 블록 종류 판정."""
    for b in info.blocks:
        b.linked_rows = []
    for r in cs.rows:
        if r.qty_input and r.qty_input[0] == "link":
            _, s, lr, _ = r.qty_input
            for b in info.blocks:
                if b.sheet == s and b.header_row <= lr <= max(b.region_end, b.subtotal_row + 4):
                    b.linked_rows.append(r.row)
                    break
    rows_by = {r.row: r for r in cs.rows}
    for b in info.blocks:
        texts = b.title
        for rr in b.linked_rows:
            cr = rows_by[rr]
            texts += f" {cr.label} {cr.name}"
        key = rules.material_key(b.title)
        if rules.has_any(texts, rules.LINING_WORDS) and not rules.has_any(b.title, ["원단"]):
            b.kind = "lining"
        elif key is not None and not rules.has_any(b.title, ["원단", "안감"]):
            b.kind, b.key = "reinforcement", key
        elif b.unit_hint == "SF" and not rules.has_any(b.title, ["원단"]):
            b.kind = "leather"
        else:
            b.kind = "fabric"
