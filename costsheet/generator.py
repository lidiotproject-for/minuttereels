"""중국 집계표 + 브랜드 양식 → 원가계산서 작성."""
from __future__ import annotations

import datetime as dt
import io
import re
import os
import warnings
from dataclasses import dataclass, field

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from . import profiles, rules
from . import simplify as SIMP
from . import template as T
from .china import Accessory, Block, ChinaSheet
from .prices import PriceBook, PriceHit, template_price_rows
from .util import is_formula, is_number, merged_top_left, norm
from .xlrows import RowMap, copy_row, insert_rows

FILL_DONE = PatternFill("solid", fgColor="DDEBF7")     # 자동으로 채운 칸 (하늘색)
FILL_EST = PatternFill("solid", fgColor="FCE4D6")      # 추정 단가 (주황)
FILL_CHECK = PatternFill("solid", fgColor="FFFF00")    # 확인필요 (노랑)


@dataclass
class Options:
    apply_reinforcement_rule: bool = True   # 보강재 기준표 나누는 값 + 1.5 여유 적용
    color_cells: bool = True
    keep_other_sheets: bool = False         # 다른 원가서 시트 남기기
    ai_price_picks: dict = field(default_factory=dict)   # 부자재명 → (단가, 업체, 근거)
    photo_mode: str = "china"        # china: 소요량 파일 사진 / custom: photo_data / none: 사진 없음 / keep: 양식 사진 그대로
    photo_index: int | None = None   # china 일 때 몇 번째 사진 (None = 맨 위)
    photo_data: bytes | None = None  # custom 일 때 이미지
    photo_fill: bool = False         # True: 사진 자리에 꽉 차게(가장자리 잘림)
    simple_names: bool = True        # 부자재·새 보강재 이름을 '철오링 10*2T' 처럼 간소화, 도금은 비고 칸
    origins: dict = field(default_factory=dict)   # 부자재명 → '중국' / '한국' (화면에서 고친 값)


@dataclass
class Inputs:
    style_no: str = ""
    sample_no: str = ""
    product_name: str = ""
    season: str = ""
    date: dt.date | None = None


@dataclass
class ReportLine:
    level: str      # ok / est / check / warn
    area: str
    item: str
    detail: str


@dataclass
class Result:
    xlsx: bytes
    filename: str
    lines: list[ReportLine]
    summary: dict


# ---------------------------------------------------------------------------
def list_brands(template_dir: str) -> list[str]:
    out = []
    for f in sorted(os.listdir(template_dir)):
        if f.lower().endswith(".xlsx") and not f.startswith("~$"):
            out.append(os.path.splitext(f)[0])
    return out


def load_template(template_dir: str, brand: str):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        return openpyxl.load_workbook(os.path.join(template_dir, f"{brand}.xlsx"))


def cost_sheet_names(template_dir: str, brand: str) -> list[str]:
    wb = load_template(template_dir, brand)
    return list(T.analyse(wb).cost_sheets.keys())


# ---------------------------------------------------------------------------
class Writer:
    """칸 쓰기 + 색칠 + 보고 기록."""

    def __init__(self, wb, opts: Options, lines: list[ReportLine]):
        self.wb, self.opts, self.lines = wb, opts, lines

    def put(self, sheet, row, col, value, fill=FILL_DONE, force=False):
        ws = self.wb[sheet]
        r, c, _, _ = merged_top_left(ws, row, col)
        cell = ws.cell(r, c)
        if is_formula(cell.value) and not force:
            return False
        cell.value = value
        if self.opts.color_cells and fill is not None:
            cell.fill = fill
        return True

    def clear(self, sheet, row, col):
        ws = self.wb[sheet]
        r, c, _, _ = merged_top_left(ws, row, col)
        cell = ws.cell(r, c)
        if cell.value is not None and not is_formula(cell.value):
            cell.value = None

    def flag(self, sheet, row, col, note: str):
        ws = self.wb[sheet]
        r, c, _, _ = merged_top_left(ws, row, col)
        cell = ws.cell(r, c)
        if self.opts.color_cells:
            cell.fill = FILL_CHECK
        try:
            cell.comment = Comment(note, "자동작성")
        except Exception:
            pass

    def log(self, level, area, item, detail):
        self.lines.append(ReportLine(level, area, item, detail))


# ---------------------------------------------------------------------------
def _reinf_net(blk: Block, opts: Options):
    """보강재 NET (YD 등): 기준표 적용 시 나누는 값 교체 + 가로·세로 +1.5."""
    if opts.apply_reinforcement_rule and blk.key is not None:
        div, _ = rules.standard_divisor(blk.key)
        if div:
            return blk.net(div, 1.5), div, 1.5
    return blk.net(), blk.divisor, 0.0


def _block_sum_ref(info, blk_t: T.YieldBlock, cs: T.CostSheet, wb) -> str | None:
    """요척 블록 합계를 원가서에서 끌어올 수식 (같은 시트 다른 블록의 기존 연결을 본뜸)."""
    for r in cs.rows:
        if r.qty_input and r.qty_input[0] == "link":
            _, s, lr, lc = r.qty_input
            for b in info.blocks:
                if b.sheet == s and b.layout == blk_t.layout and b.header_row <= lr <= b.region_end + 4 and b is not blk_t:
                    off = lr - b.subtotal_row
                    sheet_ref = f"'{s}'" if any(ch in s for ch in " ()-.") else s
                    return f"=SUM({sheet_ref}!{get_column_letter(lc)}{blk_t.subtotal_row + off})"
    # 본뜰 연결이 없으면: 원가서에 LOSS 칸이 있으면 NET 합계, 없으면 LOSS 포함 합계
    ws_b = wb[blk_t.sheet]
    has_loss = bool(cs.cols.get("loss")) and cs.cols["loss"] < (cs.cols.get("price") or 99)
    hdr_txt = {c: norm(ws_b.cell(r, c).value) for r in (blk_t.header_row, blk_t.header_row + 1)
               for c in range(blk_t.qty_col, blk_t.qty_col + 8) if ws_b.cell(r, c).value}
    want = ("사용요척계",) if has_loss else ("총작업요척",)
    col = next((c for c, t in sorted(hdr_txt.items()) if any(w in t for w in want)), None)
    if col is None:
        return None
    sheet_ref = f"'{blk_t.sheet}'" if any(ch in blk_t.sheet for ch in " ()-.") else blk_t.sheet
    return f"=SUM({sheet_ref}!{get_column_letter(col)}{blk_t.subtotal_row})"


LF_BRANDS = {"ATHE", "DAKS MEN", "DAKS WOMEN", "HAZZYS", "JILL"}


def _block_title_cell(tb):
    """요척 블록의 자재명 칸 (행, 열). 세부명형은 머리글 위 줄 A, 싸이즈형은 머리글 줄 A. 사용 부위형(제목 칸 없음)은 None."""
    if tb.layout == "detail":
        return (tb.header_row - 1, 1)
    if tb.layout == "size":
        return (tb.header_row, 1)
    return None


def _title_ref(tb, tcell, R):
    from openpyxl.utils import get_column_letter
    return f"='{tb.sheet}'!{get_column_letter(tcell[1])}{R(tb.sheet, tcell[0])}"


def generate(china: ChinaSheet, template_dir: str, brand: str, inputs: Inputs,
             price_book: PriceBook | None = None, sheet_name: str | None = None,
             opts: Options | None = None) -> Result:
    opts = opts or Options()
    prof = profiles.get(brand)
    lines: list[ReportLine] = []
    wb = load_template(template_dir, brand)
    info = T.analyse(wb)
    if not info.cost_sheets:
        raise ValueError(f"{brand}: 원가서 표(품목·단가 머리글)를 찾지 못했습니다.")
    if sheet_name not in info.cost_sheets:
        sheet_name = next(iter(info.cost_sheets))
    cs = info.cost_sheets[sheet_name]
    T.link_blocks(info, cs)
    ws = wb[sheet_name]
    # 원가서 원자재 이름을 요척 블록 제목에서 끌어오기 (LF 계열 제외, 성식 삼촌 요청 12-29)
    pull_names = brand not in LF_BRANDS
    W = Writer(wb, opts, lines)
    cols = cs.cols
    price_brands = prof.get("price_brands", [])

    # 양식 자체 단가 (지우기 전에 기억)
    own_prices = PriceBook()
    own_prices.add_template_rows(brand, template_price_rows(ws, cs))
    loss_by_kind: dict[str, float] = {}
    for r in cs.rows:
        if r.category == "reinforcement" and r.loss_col and r.key:
            v = ws.cell(r.row, r.loss_col).value
            if is_number(v):
                loss_by_kind.setdefault(r.key.kind, float(v))

    def find_price(name: str) -> PriceHit | None:
        if name in opts.ai_price_picks:
            p, v, why = opts.ai_price_picks[name]
            return PriceHit(p, v or "", "ai", why, 1.0) if p else None
        h = own_prices.lookup(name, price_brands, brand, threshold=0.8)
        if h is None and price_book is not None:
            h = price_book.lookup(name, price_brands, brand)
        return h

    # ------------------------------------------------------------------
    # 1. 연결 계획: 중국 블록 → 양식 자리
    # ------------------------------------------------------------------
    rows_by = {r.row: r for r in cs.rows}
    block_slots = [b for b in info.blocks]
    used_blocks: set[int] = set()
    used_rows: set[int] = set()
    block_plan: list[tuple[T.YieldBlock, Block]] = []       # 요척 시트에 치수 기입
    cell_plan: list[tuple[T.CostRow, Block, float]] = []    # 원가서 칸에 NET 기입
    link_plan: list[tuple[T.CostRow, T.YieldBlock, str]] = []   # 빈 원자재 행에 연결 수식
    unplaced: list[Block] = []

    def linked_first(bs):
        return sorted(bs, key=lambda b: (0 if b.linked_rows else 1, min(b.linked_rows) if b.linked_rows else b.header_row))

    def take_block(kind, key=None, title=""):
        cands = [b for b in block_slots if id(b) not in used_blocks and b.kind == kind]
        if key is not None:
            cands = [b for b in cands if b.key is not None and rules.keys_match(key, b.key)]
        if kind == "fabric" and title:
            # 제목 낱말이 겹치는 블록 우선
            cands.sort(key=lambda b: 0 if any(w in b.title for w in title.split() if len(w) > 1) else 1)
            return cands[0] if cands else None
        if not cands and kind == "lining" and pull_names:
            # 요척이 가죽 → 안감 → 원단 순이라 안감 블록이 따로 없으면(VUNQUE '젤리' 등) 남은 원단 블록 중 위쪽을 안감 자리로
            cands = sorted([b for b in block_slots if id(b) not in used_blocks and b.kind == "fabric"],
                           key=lambda b: (b.sheet, b.header_row))
            return cands[0] if cands else None
        cands = linked_first(cands)
        return cands[0] if cands else None

    def take_cell_row(pred):
        for r in cs.rows:
            if r.row in used_rows or not r.qty_input or r.qty_input[0] != "cell":
                continue
            if pred(r):
                return r
        return None

    def unit_of(r):
        for k in ("unit", "spec"):
            if cols.get(k):
                u = norm(ws.cell(r.row, cols[k]).value)
                if u in ("SF", "S/F", "YD", "Y/D", "M", "EA"):
                    return u
        return ""

    for blk in china.blocks:
        if blk.kind == "reinforcement":
            continue
        tb = take_block(blk.kind, title=blk.title)
        if tb is not None:
            used_blocks.add(id(tb))
            block_plan.append((tb, blk))
            for rr in tb.linked_rows:
                used_rows.add(rr)
            if not tb.linked_rows:
                # 원가서에 연결된 행이 없으면 빈 원자재 행에 연결
                free = take_cell_row(lambda r: r.section == "raw" and r.category == "raw" and not r.name)
                ref = _block_sum_ref(info, tb, cs, wb)
                if free is not None and ref:
                    used_rows.add(free.row)
                    link_plan.append((free, tb, ref))
                else:
                    W.log("check", "원자재", blk.title, f"{tb.describe()}에 치수를 넣었지만 원가서에 연결할 빈 행이 없음 → 원가서에 직접 연결 필요")
            continue
        # 블록 자리가 없으면 원가서 칸에 NET 직접
        if blk.kind == "leather":
            r = take_cell_row(lambda r: r.category == "raw" and unit_of(r) in ("SF", "S/F")) or \
                take_cell_row(lambda r: r.category == "raw" and r.section == "raw" and not r.name) or \
                take_cell_row(lambda r: r.category == "raw" and r.section == "raw" and unit_of(r) not in ("YD", "Y/D", "M"))
        elif blk.kind == "lining":
            # 안감 행이 없는 양식(VUNQUE 등)은 원자재 칸의 빈 행에 넣음 (2026-12-28 실제 파일 점검)
            r = take_cell_row(lambda r: r.category == "lining") or \
                take_cell_row(lambda r: r.category == "raw" and r.section == "raw" and not r.name)
        else:
            r = take_cell_row(lambda r: r.category == "raw" and unit_of(r) not in ("SF", "S/F") and r.name) or \
                take_cell_row(lambda r: r.category == "raw")
        if r is not None:
            used_rows.add(r.row)
            cell_plan.append((r, blk, blk.net() or 0))
        else:
            unplaced.append(blk)

    # 보강재
    reinf_new: list[tuple[Block, float]] = []
    for blk in [b for b in china.blocks if b.kind == "reinforcement"]:
        net, div, allow = _reinf_net(blk, opts)
        note = f"나누는 값 {div:,.0f}" + (f", 가로·세로 +{allow}" if allow else "") if div else "나누는 값 없음"
        if opts.apply_reinforcement_rule and blk.divisor and div and abs(div - blk.divisor) > 1:
            note += f" (공장 {blk.divisor:,.0f} → 기준표)"
        if rules.standard_divisor(blk.key)[0] is None:
            note += " · 기준표에 없는 자재 → 공장 값 그대로 (확인필요)"
        target = None
        # (a) 키가 맞는 원가서 행 (연결 or 칸)
        for strict in (True,):   # 규격이 다르면 억지로 넣지 않고 새 행 추가
            for r in cs.rows:
                if r.row in used_rows or r.category != "reinforcement" or r.key is None:
                    continue
                if rules.keys_match(blk.key, r.key, strict=strict):
                    target = r
                    break
            if target:
                if not strict:
                    note += f" · 규격 다름: 양식 '{target.name}'에 넣음 (확인필요)"
                break
        if target is not None:
            used_rows.add(target.row)
            if target.qty_input and target.qty_input[0] == "link":
                tb = next((b for b in block_slots if target.row in b.linked_rows), None)
                if tb is not None:
                    used_blocks.add(id(tb))
                    block_plan.append((tb, blk))
                    W.log("ok", "보강재", blk.title, f"{tb.describe()}에 치수 기입 (원가서 {target.row}행 '{target.name}' 연결)")
                    continue
            cell_plan.append((target, blk, net or 0))
            W.log("ok" if "확인필요" not in note else "check", "보강재", blk.title,
                  f"원가서 {target.row}행 '{target.name}' NET {net:.3f} ({note})")
            continue
        # (b) 키가 맞는 요척 블록(연결 없는)
        tb = take_block("reinforcement", key=blk.key)
        if tb is not None:
            used_blocks.add(id(tb))
            block_plan.append((tb, blk))
            W.log("check", "보강재", blk.title, f"{tb.describe()}에 치수 기입 — 원가서 연결 확인필요")
            continue
        reinf_new.append((blk, net or 0))
        blk._note = note  # type: ignore[attr-defined]

    # ------------------------------------------------------------------
    # 2. 부자재 자리 배정
    # ------------------------------------------------------------------
    acc_rows = [r for r in cs.rows if r.section != "raw" and r.category in ("accessory", "empty")
                and r.row not in used_rows]
    # 부자재 영역: 첫 부자재 행 ~ 마지막 부자재 행 (보강재/소모재 사이 빈 줄 제외)
    groups_present = {r.group for r in acc_rows if r.group}
    slots: dict[str, list[int]] = {}
    # 빈 줄은 부자재 행과 (빈 줄만 사이에 두고) 이어져 있을 때만 자리로 씀.
    # 보강재·소모재 아래 빈 줄은 쓰지 않음 (부자재가 보강재 밑으로 갈라져 들어가는 문제, 2026-12-23)
    ordered = sorted(cs.rows, key=lambda r: r.row)
    near_acc: set[int] = set()
    run: list = []
    for r in ordered + [None]:
        if r is not None and r.category == "empty":
            run.append(r)
            continue
        before = run[0] and rows_by.get(run[0].row - 1) if run else None
        if run and ((before and before.category == "accessory") or (r is not None and r.category == "accessory")):
            near_acc.update(x.row for x in run)
        run = []
    for r in acc_rows:
        if r.category == "empty" and r.row not in near_acc:
            continue
        slots.setdefault(r.group or "", []).append(r.row)
    # 구분 글자 없는 부자재 칸이 여러 덩어리로 흩어진 양식(EASTEND·EEREP·VUNQUE 등):
    # 장식·지퍼가 가장 많은 한 덩어리만 쓰고, 모자라면 그 덩어리 끝에 행을 추가 → 한곳에 순서대로 들어감
    if len(slots.get("", [])) > 1:
        runs, cur = [], []
        for rr in sorted(slots[""]):
            if cur and rr != cur[-1] + 1:
                runs.append(cur)
                cur = []
            cur.append(rr)
        runs.append(cur)
        if len(runs) > 1:
            def run_score(run):
                acc = [rows_by[x] for x in run if rows_by.get(x) and rows_by[x].category == "accessory"]
                hw = sum(1 for x in acc if rules.accessory_rank(x.name)[0] < 60)
                return (hw, len(acc), -run[0])
            slots[""] = max(runs, key=run_score)

    def item_group(a: Accessory) -> list[str]:
        g = rules.accessory_group(a.name)
        if g == "zipper" and rules.zipper_or_slider(a.name) == "hardware_zip" and "hardware" in groups_present:
            g = "hardware"
        if groups_present:
            # 구분 글자(지퍼/장식/웨빙)가 있는 양식: 자기 묶음 안에서만, 모자라면 그 묶음에 행 추가
            if g in slots:
                return [g]
            return [x for x in ("hardware", "zipper", "webbing", "") if x in slots][:1]
        return [""] if "" in slots else list(slots)[:1]

    # 묶음별 항목 (중국 집계표 순서 유지)
    if not slots:
        # 부자재 자리가 아예 없는 양식: 원자재 다음 첫 행 위치에 추가
        first_sub = min((r.row for r in cs.rows if r.section != "raw"), default=cs.last_row)
        slots[""] = []
        slot_anchor_default = first_sub
    else:
        slot_anchor_default = None
    group_items: dict[str, list[Accessory]] = {}
    for a in china.accessories:
        g = item_group(a)
        group_items.setdefault(g[0] if g else "", []).append(a)
    # 양식 순서 규칙대로 정렬: 장식 → 지퍼·슬라이더·풀러·치절도메 → 웨빙류 (rules.ACC_ORDER)
    order_ix = {id(a): i for i, a in enumerate(china.accessories)}
    for g in group_items:
        group_items[g].sort(key=lambda a: rules.accessory_order_key(a.name, order_ix[id(a)], g))
    overflow: dict[int, list[Accessory]] = {}       # anchor row → 추가로 필요한 줄 수만큼의 항목
    group_anchor: dict[str, int] = {}
    for g, items in group_items.items():
        have = slots.get(g, [])
        extra = len(items) - len(have)
        if extra > 0:
            anchor = have[-1] if have else (slot_anchor_default or ([r.row for r in acc_rows] or [cs.first_row])[-1])
            group_anchor[g] = anchor
            overflow.setdefault(anchor, []).extend(items[len(have):])

    # 새 보강재 행: 마지막 보강재 행 뒤
    reinf_anchor = max((r.row for r in cs.rows if r.category == "reinforcement"), default=None)
    if reinf_anchor is None:
        reinf_anchor = max((r.row for r in cs.rows if r.category in ("accessory", "empty")), default=cs.last_row - 1)

    # 요척 블록 칸 부족
    block_inserts = []
    for tb, blk in block_plan:
        need = len(blk.parts) - tb.capacity
        if need > 0:
            block_inserts.append((tb, need))

    # ------------------------------------------------------------------
    # 3. 행 삽입 (아래쪽부터)
    # ------------------------------------------------------------------
    rmap = RowMap()
    ins_ops = []   # (sheet, idx, n, style_row)
    # 묶음 마지막 행 '앞'에 넣어야 병합 글자·SUM 범위가 함께 늘어난다
    for anchor, items in overflow.items():
        ins_ops.append((sheet_name, anchor, len(items), anchor))
    if reinf_new:
        ins_ops.append((sheet_name, reinf_anchor, len(reinf_new), reinf_anchor))
    for tb, need in block_inserts:
        ins_ops.append((tb.sheet, tb.data_end, need, tb.data_end))
    # 같은 위치 삽입은 합침
    merged: dict[tuple, list] = {}
    for s, idx, n, st in ins_ops:
        key = (s, idx)
        if key in merged:
            merged[key][0] += n
        else:
            merged[key] = [n, st]
    order = sorted(merged.items(), key=lambda kv: (kv[0][0], -kv[0][1]))
    for (s, idx), (n, st) in order:
        insert_rows(wb, wb[s], idx, n, style_row=st)
        rmap.add(s, idx, n)
        W.log("ok", "행 삽입", s, f"{idx}행 앞에 {n}줄 추가 (수식·서식 복사)")

    def R(sheet, row):
        return rmap(sheet, row)

    # 같은 앵커에 부자재·보강재가 함께 들어갈 때 순서: 부자재 먼저
    new_rows_cursor: dict[tuple, int] = {}

    def new_row(sheet, anchor):
        k = new_rows_cursor.get((sheet, anchor), 0)
        new_rows_cursor[(sheet, anchor)] = k + 1
        # 삽입된 줄은 원래 anchor 자리부터 (anchor 행은 그 아래로 밀림)
        n_here = merged.get((sheet, anchor), [0])[0]
        return R(sheet, anchor) - n_here + k

    # ------------------------------------------------------------------
    # 4. 머리 정보
    # ------------------------------------------------------------------
    hdr = dict(cs.header_cells)
    for f, addr in prof.get("header", {}).items():
        c = openpyxl.utils.cell.coordinate_from_string(addr)
        hdr[f] = (c[1], openpyxl.utils.column_index_from_string(c[0]))
    values = {
        "style": inputs.style_no,
        "sample": inputs.sample_no,
        "name": inputs.product_name or china.product_name,
        "date": inputs.date or dt.date.today(),
        "season": inputs.season,
    }
    for f, (r, c) in hdr.items():
        v = values.get(f)
        if v in (None, ""):
            if f in ("style", "sample"):
                W.clear(sheet_name, r, c)     # 이전 제품 번호는 지움 (모르면 공란)
            continue
        if f == "date":
            v = dt.datetime.combine(v, dt.time())
        W.put(sheet_name, r, c, v)
    # 요척 시트 머리 (스타일/제품코드)
    for s in {b.sheet for b in info.blocks}:
        wss = wb[s]
        for row in wss.iter_rows(min_row=1, max_row=8):
            for cell in row:
                t = norm(cell.value)
                if t in ("스타일", "스타일NO.", "스타일NO", "DESIGNNO#") and inputs.style_no:
                    _, _, ec, _ = merged_top_left(wss, cell.row, cell.column)
                    tgt = wss.cell(cell.row, ec + 1)
                    if tgt.value in (None, ""):
                        W.put(s, cell.row, ec + 1, inputs.style_no)
                elif t == "품명" and (inputs.product_name or china.product_name):
                    W.put(s, cell.row, cell.column + 1, inputs.product_name or china.product_name)

    # ------------------------------------------------------------------
    # 5. 요척 블록 채우기 / 비우기
    # ------------------------------------------------------------------
    filled_blocks = {id(tb) for tb, _ in block_plan}
    extra_by_block = {id(tb): need for tb, need in block_inserts}
    for tb in info.blocks:
        wss = wb[tb.sheet]
        start = R(tb.sheet, tb.data_start)
        end = R(tb.sheet, tb.data_end) + extra_by_block.get(id(tb), 0)
        # 기존 치수 지우기
        for r in range(start, end + 1):
            for c in (tb.name_col, tb.w_col, tb.h_col, tb.qty_col):
                W.clear(tb.sheet, r, c)
        if id(tb) not in filled_blocks:
            continue
    for tb, blk in block_plan:
        start = R(tb.sheet, tb.data_start)
        for i, p in enumerate(blk.parts):
            r = start + i
            if i > 0:
                _ensure_row_formulas(wb[tb.sheet], start, r, tb)
            W.put(tb.sheet, r, tb.name_col, p.name)
            W.put(tb.sheet, r, tb.w_col, p.w)
            W.put(tb.sheet, r, tb.h_col, p.h)
            W.put(tb.sheet, r, tb.qty_col, p.qty)
        if blk.kind != "reinforcement":
            W.log("ok", {"leather": "가죽", "lining": "안감", "fabric": "원단"}.get(blk.kind, blk.kind), blk.title,
                  f"{tb.describe()}에 {len(blk.parts)}개 부위 기입 (공장 NET {blk.net() or 0:.3f} {blk.unit})")
        tcell = _block_title_cell(tb) if (pull_names and blk.kind != "reinforcement") else None
        if tcell:
            W.put(tb.sheet, R(tb.sheet, tcell[0]), tcell[1], blk.title)
        for rr in (tb.linked_rows if blk.kind != "reinforcement" else []):
            _write_block_info(W, sheet_name, R(sheet_name, rr), cols, blk)
            if tcell:
                W.put(sheet_name, R(sheet_name, rr), cols["name"], _title_ref(tb, tcell, R), force=True)
            elif pull_names:
                # 요척에 자재명 칸이 없는 블록(사용 부위형): 이전 제품 이름 대신 이번 자재명
                W.put(sheet_name, R(sheet_name, rr), cols["name"], blk.title, fill=FILL_CHECK, force=True)
            if tb.kind != blk.kind and cols.get("price"):
                # 다른 자재 자리(예: 원단 블록)를 안감으로 쓴 경우 이전 단가는 맞지 않으므로 다시 찾음
                W.clear(sheet_name, R(sheet_name, rr), cols["price"])
                _put_price(W, sheet_name, R(sheet_name, rr), cols, find_price(blk.title), blk.title)
            cr = rows_by[rr]
            W.flag(sheet_name, R(sheet_name, rr), cols["name"],
                   f"중국 집계표 '{blk.title}' 요척 연결됨. 자재명·업체·단가가 이번 제품과 맞는지 확인")
            W.log("check", "원자재명", cr.name or cr.label, f"원가서 {R(sheet_name, rr)}행: 이전 제품 자재명/단가 그대로 → 확인필요")

    for free_row, tb, ref in link_plan:
        r = R(sheet_name, free_row.row)
        qc = free_row.qty_input[1]
        W.put(sheet_name, r, qc, ref, force=True)
        blk = next(b for t, b in block_plan if t is tb)
        tcell = _block_title_cell(tb) if pull_names else None
        W.put(sheet_name, r, cols["name"], _title_ref(tb, tcell, R) if tcell else blk.title, fill=FILL_CHECK, force=True)
        ucol = cols.get("unit")
        if ucol and not norm(ws.cell(r, ucol).value):
            W.put(sheet_name, r, ucol, "SF" if blk.kind == "leather" else (blk.unit or "YD"))
        W.log("check", "원자재", blk.title, f"원가서 {r}행에 {ref} 연결 — 자재명·업체·단가 입력 필요")

    for tb in info.blocks:
        if id(tb) in filled_blocks:
            continue
        for rr in tb.linked_rows:
            cr = rows_by[rr]
            if tb.kind == "reinforcement" or cr.category == "reinforcement":
                W.log("ok", "보강재", cr.name or tb.title, f"이번 제품에 없음 → {tb.describe()} 비움")
                continue
            # 이전 제품 자재명이 남아 있으면 이번 자재로 오해하므로 표시 (예: VUNQUE '젤리')
            if cr.name:
                W.put(sheet_name, R(sheet_name, rr), cols["name"], f"{cr.name} (이전 제품·이번 없음)", fill=FILL_CHECK)
            W.flag(sheet_name, R(sheet_name, rr), cols["name"],
                   "이전 제품에서 쓰던 자재입니다. 이번 소요량 파일에 없어 소요량을 0으로 비웠습니다. 필요 없으면 줄을 지워도 됩니다.")
            W.log("check", "원자재", cr.name or cr.label or tb.title, f"중국 집계표에 해당 자재 없음 → {tb.describe()} 비움, 원가서 {R(sheet_name, rr)}행 0")

    # ------------------------------------------------------------------
    # 6. 원가서 칸 (NET 직접)
    # ------------------------------------------------------------------
    for r, blk, net in cell_plan:
        row = R(sheet_name, r.row)
        qc = r.qty_input[1]
        W.put(sheet_name, row, qc, round(net, 3))
        if blk.kind != "reinforcement" and not r.name:
            W.put(sheet_name, row, cols["name"], blk.title, fill=FILL_CHECK)
            ucol = cols.get("unit") or cols.get("spec")
            if ucol:
                W.put(sheet_name, row, ucol, "SF" if blk.kind == "leather" else (blk.unit or "YD"))
        _write_block_info(W, sheet_name, row, cols, blk)
        if blk.kind != "reinforcement":
            W.flag(sheet_name, row, cols["name"], f"중국 '{blk.title}' NET {net:.3f} 기입. 자재명·단가 확인")
            W.log("check", "원자재", blk.title, f"원가서 {row}행 '{r.name}' NET {net:.3f} (자재명·단가 확인필요)")
        elif cols.get("unit") and blk.unit:
            cur = norm(ws.cell(row, cols["unit"]).value)
            if cur and cur != norm(blk.unit) and not is_formula(ws.cell(row, cols["unit"]).value):
                W.flag(sheet_name, row, cols["unit"], f"양식 단위 {cur}, 중국 계산 단위 {blk.unit}")
                W.log("check", "보강재", blk.title, f"단위 다름: 양식 {cur} / 계산 {blk.unit} → 확인필요")

    # 매칭 안 된 원자재·보강재 칸 비우기
    for r in cs.rows:
        if r.row in used_rows or not r.qty_input or r.qty_input[0] != "cell":
            continue
        if r.category in ("reinforcement", "raw", "lining"):
            row = R(sheet_name, r.row)
            v = ws.cell(row, r.qty_input[1]).value
            if v not in (None, "", 0):
                W.clear(sheet_name, row, r.qty_input[1])
                if r.category != "reinforcement":
                    W.flag(sheet_name, row, cols["name"], "중국 집계표에 대응 자재가 없어 소요량을 비웠습니다.")
                    W.log("check", "원자재", r.name, f"원가서 {row}행 소요량 비움 (대응 자재 없음)")
                else:
                    W.log("ok", "보강재", r.name, f"이번 제품에 없음 → {row}행 소요량 비움")

    # 새 보강재 행
    for blk, net in reinf_new:
        row = new_row(sheet_name, reinf_anchor)
        _strip_links(ws, row)
        _clear_row_inputs(W, ws, sheet_name, row, cols)
        W.put(sheet_name, row, cols["name"], (opts.simple_names and SIMP.simplify(blk.title, "보강재").name) or blk.title)
        b_origin = opts.origins.get(blk.title) or blk.origin or "중국"
        b_vendor, b_note, b_check = vendor_text(b_origin, blk.maker)
        if cols.get("vendor"):
            W.put(sheet_name, row, cols["vendor"], b_vendor)
            if b_check:
                W.flag(sheet_name, row, cols["vendor"], "한국 자재: 업체명 확인필요")
        if b_note and cols.get("note"):
            W.put(sheet_name, row, cols["note"], b_note)
        if cols.get("supply"):
            W.put(sheet_name, row, cols["supply"], b_origin)
        if cols.get("unit"):
            W.put(sheet_name, row, cols["unit"], blk.unit or "YD")
        qc = _row_qty_col(ws, row, cs)
        if qc:
            W.put(sheet_name, row, qc, round(net, 3))
        lc = _row_loss_col(ws, row, cs)
        if lc:
            loss = loss_by_kind.get(blk.key.kind) if blk.key else None
            if loss is None:
                loss = rules.standard_divisor(blk.key)[1] if blk.key else None
            if loss is None:
                loss = blk.loss
            if loss is not None:
                W.put(sheet_name, row, lc, loss)
        hit = find_price(blk.title)
        _put_price(W, sheet_name, row, cols, hit, blk.title)
        W.log("check", "보강재", blk.title, f"양식에 없는 보강재 → {row}행 새로 추가, NET {net:.3f} ({getattr(blk, '_note', '')})")

    # ------------------------------------------------------------------
    # 7. 부자재
    # ------------------------------------------------------------------
    for g in set(slots) | set(group_items):
        items = group_items.get(g, [])
        rows_final = sorted(R(sheet_name, r) for r in slots.get(g, []))
        if g in group_anchor:
            anchor = group_anchor[g]
            n_new = len(items) - len(slots.get(g, []))
            rows_final = sorted(rows_final + [new_row(sheet_name, anchor) for _ in range(n_new)])
            W.log("ok", "행 삽입", {"zipper": "지퍼", "hardware": "장식", "webbing": "웨빙"}.get(g, "부자재"),
                  f"부자재 칸이 모자라 {n_new}줄 추가")
        for i, row in enumerate(rows_final):
            if i < len(items):
                a = items[i]
                hit = find_price(a.name)
                origin = opts.origins.get(a.name) or a.origin or guess_origin(hit, brand)
                _write_accessory(W, ws, sheet_name, row, cols, cs, a, hit, brand, opts.simple_names, origin)
            else:
                _clear_row_inputs(W, ws, sheet_name, row, cols)

    # ------------------------------------------------------------------
    # 7-2. 소모·포장 (자재집계표 ⑤ 표가 있을 때만)
    # ------------------------------------------------------------------
    if not any(c.qty is not None or c.color for c in china.consumables):
        n_cons = sum(1 for r in cs.rows if r.category == "consumable" and r.name)
        if n_cons:
            W.log("check", "소모·포장", f"{n_cons}개 항목",
                  "자재집계표에 ⑤ 소모·포장 값이 없어 양식(이전 제품) 값 그대로 → 불박·재봉사·포장 등 확인필요")
    if china.consumables:
        cons_rows = [r for r in sorted(cs.rows, key=lambda r: r.row) if r.category == "consumable" and r.name]
        used: set[int] = set()
        for c in china.consumables:
            if c.qty is None and not c.color and c.price is None:
                continue
            g = consumable_group(c.name)
            cands = [r for r in cons_rows if r.row not in used and g and consumable_group(r.name) == g]
            if not cands:
                W.log("check", "소모·포장", c.name,
                      "원가서에 맞는 칸이 없음 → 직접 넣어 주세요" + (f" (소요량 {c.qty:g} {c.unit})" if c.qty is not None else ""))
                continue
            from difflib import SequenceMatcher
            score = lambda r: SequenceMatcher(None, norm(r.name), norm(re.sub(r"[\u4e00-\u9fff/]+", "", c.name))).ratio()
            best = max(cands, key=score)
            used.add(best.row)
            row = R(sheet_name, best.row)
            if score(best) < 0.5:
                W.flag(sheet_name, row, cols["name"], f"자재집계표 '{c.name}' 를 이 칸에 넣었습니다. 같은 항목인지 확인")
            qc = _row_qty_col(ws, row, cs)
            if c.qty is not None:
                if qc:
                    W.put(sheet_name, row, qc, c.qty)
                else:
                    W.flag(sheet_name, row, cols["name"], f"자재집계표 소요량 {c.qty:g} — 이 칸은 수식이라 직접 확인")
            if c.price is not None and cols.get("price"):
                W.put(sheet_name, row, cols["price"], c.price)
            if c.color:
                tgt = cols.get("spec") or cols.get("note")
                if tgt:
                    W.put(sheet_name, row, tgt, c.color)
            origin = c.origin or "중국"
            if c.origin or c.maker:
                vendor, v_note, check = vendor_text(origin, c.maker)
                if cols.get("vendor"):
                    W.put(sheet_name, row, cols["vendor"], vendor)
                    if check:
                        W.flag(sheet_name, row, cols["vendor"], "한국 자재: 업체명 확인필요")
                if cols.get("supply"):
                    W.put(sheet_name, row, cols["supply"], origin)
            W.log("ok", "소모·포장", c.name, f"원가서 {row}행 '{best.name}'에 기입")

    for blk in unplaced:
        W.log("warn", "미배치", blk.title, f"양식에 넣을 자리를 찾지 못함 (공장 NET {blk.net() or 0:.3f} {blk.unit}) → 직접 입력 필요")
    for w in china.warnings:
        W.log("warn", "중국 집계표", "", w)

    # ------------------------------------------------------------------
    # 7-1. 제품 사진
    # ------------------------------------------------------------------
    _place_photo(W, ws, cs, china, opts)

    # ------------------------------------------------------------------
    # 8. 다른 원가서 시트 정리 + 확인 시트
    # ------------------------------------------------------------------
    if not opts.keep_other_sheets:
        for name in list(info.cost_sheets):
            if name != sheet_name:
                del wb[name]
    wb.active = wb.sheetnames.index(sheet_name)
    _add_report_sheet(wb, lines, china, brand, sheet_name, inputs)
    try:
        wb.calculation.fullCalcOnLoad = True
    except Exception:
        pass

    _quote_sheet_refs(wb)
    bio = io.BytesIO()
    wb.save(bio)
    fn_base = inputs.style_no or inputs.sample_no or inputs.product_name or china.product_name or "원가계산서"
    filename = f"{_safe(fn_base)}_{_safe(brand)}_원가계산서.xlsx"
    summary = {
        "brand": brand, "sheet": sheet_name,
        "blocks": len(block_plan), "cells": len(cell_plan), "accessories": len(china.accessories),
        "check": sum(1 for l in lines if l.level in ("check", "warn")),
        "est": sum(1 for l in lines if l.level == "est"),
    }
    return Result(bio.getvalue(), filename, lines, summary)


# ---------------------------------------------------------------------------
def _safe(s: str) -> str:
    return "".join(ch for ch in str(s).strip() if ch not in '\\/:*?"<>|').replace(" ", "_")[:60]


def _ensure_row_formulas(ws, src_row, dst_row, tb: T.YieldBlock):
    """요척 블록 새 줄에 첫 줄의 수식·고정 글자(CM 등)가 없으면 복사."""
    from openpyxl.formula.translate import Translator
    for c in range(max(1, tb.name_col), tb.qty_col + 8):
        s = ws.cell(src_row, c)
        d = ws.cell(dst_row, c)
        if d.value not in (None, ""):
            continue
        if is_formula(s.value):
            try:
                d.value = Translator(s.value, origin=s.coordinate).translate_formula(d.coordinate)
            except Exception:
                pass
        elif isinstance(s.value, str) and c not in (tb.name_col, tb.w_col, tb.h_col, tb.qty_col) and norm(s.value) in ("CM",):
            d.value = s.value


def _row_qty_col(ws, row, cs):
    tmp = T.CostRow(row, "sub", "", "")
    T._resolve_qty(ws, tmp, cs.cols)
    return tmp.qty_input[1] if tmp.qty_input and tmp.qty_input[0] == "cell" else None


def _row_loss_col(ws, row, cs):
    tmp = T.CostRow(row, "sub", "", "")
    T._resolve_qty(ws, tmp, cs.cols)
    return tmp.loss_col


def _clear_row_inputs(W: Writer, ws, sheet, row, cols, keep_fill=True):
    for k in ("name", "vendor", "color", "spec", "unit", "qty", "net", "loss", "price", "note"):
        c = cols.get(k)
        if c:
            W.clear(sheet, row, c)
    # NET/LOSS 보조 칸 (M/N, O/P 등) 도 비움
    tmp_q = _row_qty_col(ws, row, type("X", (), {"cols": cols})())
    if tmp_q:
        W.clear(sheet, row, tmp_q)
    lc = _row_loss_col(ws, row, type("X", (), {"cols": cols})())
    if lc:
        W.clear(sheet, row, lc)


def _put_price(W: Writer, sheet, row, cols, hit: PriceHit | None, name: str):
    pc = cols.get("price")
    if not pc:
        return
    if hit and hit.price:
        W.put(sheet, row, pc, hit.price, fill=FILL_EST)
        try:
            W.wb[sheet].cell(row, pc).comment = Comment(f"추정 단가: {hit.describe()}", "자동작성")
        except Exception:
            pass
        W.log("est", "단가", name, f"{hit.price:,.0f}원 ← {hit.describe()}")
    else:
        W.flag(sheet, row, pc, "단가를 찾지 못했습니다. 직접 입력해 주세요.")
        W.log("check", "단가", name, "단가 못 찾음 → 공란 (확인필요)")


CHINA_VENDOR_FILE = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "중국업체.txt")


def china_vendors() -> list[str]:
    """중국 업체 목록 (data/중국업체.txt, 한 줄에 하나. 회사 자료라 저장소에 없음, 화면 왼쪽에서 고침)."""
    try:
        with open(CHINA_VENDOR_FILE, encoding="utf-8") as f:
            return [l.strip() for l in f if l.strip() and not l.startswith("#")]
    except OSError:
        return []


def save_china_vendors(names: list[str]) -> None:
    os.makedirs(os.path.dirname(CHINA_VENDOR_FILE), exist_ok=True)
    with open(CHINA_VENDOR_FILE, "w", encoding="utf-8") as f:
        f.write("# 중국 업체 (한 줄에 하나) — 이 업체로 쓰던 자재는 '중국'으로 구분\n")
        f.write("\n".join(n.strip() for n in names if n.strip()) + "\n")


def is_china_vendor(v: str) -> bool:
    t = norm(v)
    return "중국" in t or "증국" in t or any(norm(c) and norm(c) in t for c in china_vendors())


def _write_block_info(W: "Writer", sheet, row, cols, blk) -> None:
    """요척 블록의 컬러·구분·생산처를 원가서 행에 (자재집계표에 적혀 있을 때만)."""
    if blk.color and cols.get("color"):
        W.put(sheet, row, cols["color"], blk.color)
    if blk.origin or blk.maker:
        vendor, _, check = vendor_text(blk.origin or "중국", blk.maker)
        if cols.get("vendor"):
            W.put(sheet, row, cols["vendor"], vendor)
            if check:
                W.flag(sheet, row, cols["vendor"], "한국 자재: 업체명 확인필요")
        if cols.get("supply") and blk.origin:
            W.put(sheet, row, cols["supply"], blk.origin)


# 소모·포장 품목 묶음 (자재집계표 ⑤ ↔ 원가서 소모품 행 맞추기). 위에서부터 먼저 맞는 것.
CONSUMABLE_GROUPS = [
    ("더스트백", r"더스트|DUST"),
    ("폴리백", r"폴리백|포리백|POLY|비닐"),
    ("박스", r"박스|BOX|선화지|간지|보루지"),
    ("방습제", r"방습"),
    ("택", r"택|TAG"),
    ("라벨", r"라벨|LABEL"),
    ("불박", r"불박|FOIL|각인"),
    ("재봉사", r"재봉사|세라필|봉사|THREAD"),
    ("본드", r"본드|접착|BOND"),
    ("기리메", r"기리메|엣지|투명액|EDGE"),
    ("자수·프린팅", r"자수|프린팅|프린트|나염|엠보|인쇄(?!.*불박)"),
    ("철형·금형", r"철형|금형|몰드|MOLD"),
    ("포장", r"포장"),
]


def consumable_group(name: str) -> str:
    up = str(name or "").upper()
    for g, pat in CONSUMABLE_GROUPS:
        if re.search(pat, up, re.I):
            return g
    return ""


def guess_origin(hit: PriceHit | None, brand: str) -> str:
    """중국/한국 자동 판단: 같은 브랜드 양식에서 이 자재 업체가 한국 업체였으면 한국, 아니면 중국.
    중국 업체 목록(data/중국업체.txt)에 있는 업체는 중국."""
    if hit is not None and hit.source == f"template:{brand}" and hit.vendor:
        v = str(hit.vendor).strip()
        if v and not is_china_vendor(v) and not re.match(r"^[\d.#*=+]|MM$", v.upper()):
            return "한국"
    return "중국"


def vendor_text(origin: str, maker: str = "", template_vendor: str = "") -> tuple[str, str, bool]:
    """업체 칸에 쓸 값, 비고에 더할 말, 확인필요 여부.
    중국 → '중국' (생산처는 비고), 한국 → 생산처 > 같은 브랜드 양식 업체 > '한국'(확인필요)."""
    if origin == "본사공급":
        return "본사공급", (f"생산처 {maker}" if maker else ""), False
    if origin == "한국":
        if maker:
            return maker, "", False
        if template_vendor and not is_china_vendor(template_vendor):
            return template_vendor, "", False
        return "한국", "", True
    return "중국", (f"생산처 {maker}" if maker and norm(maker) != "중국" else ""), False


def _split_color(color: str) -> tuple[str, str]:
    """'매칭/니켈가랑' → ('매칭', '니켈가랑'): 색상과 도금 나누기."""
    col, pl = [], []
    for t in re.split(r"[/,]+", color or ""):
        t = t.strip()
        if t:
            (pl if re.search(SIMP.PLATING_WORDS + "|쌰틴", t) else col).append(t)
    return " ".join(col), " ".join(pl)


def _write_accessory(W: Writer, ws, sheet, row, cols, cs, a: Accessory, hit: PriceHit | None, brand: str = "",
                     simple: bool = True, origin: str = "중국"):
    _clear_row_inputs(W, ws, sheet, row, cols)
    name, color, notes = a.name, a.color, []
    if simple:
        sp = SIMP.simplify(a.name, "장식")
        col_part, pl_part = _split_color(a.color)
        name = sp.name or a.name                     # 모르면 원래 이름 그대로
        color = col_part
        plating = sp.plating or pl_part
        if plating:
            notes.append(plating)                    # 도금 → 비고 칸
    W.put(sheet, row, cols["name"], name)
    if cols.get("color"):
        W.put(sheet, row, cols["color"], color)
    elif color:
        notes.insert(0, color)
    if cols.get("unit"):
        W.put(sheet, row, cols["unit"], a.unit)
    if cols.get("spec"):
        sz = sorted(rules.size_tokens(a.name))
        if sz:
            W.put(sheet, row, cols["spec"], sz[0].replace("MM", "mm"))
    same_brand = hit is not None and hit.source == f"template:{brand}" and hit.vendor
    vendor, v_note, v_check = vendor_text(origin, a.maker, str(hit.vendor) if same_brand else "")
    if v_note:
        notes.append(v_note)
    if cols.get("vendor"):
        W.put(sheet, row, cols["vendor"], vendor)
        if v_check:
            W.flag(sheet, row, cols["vendor"], "한국 자재: 업체명 확인필요")
    if cols.get("supply"):
        W.put(sheet, row, cols["supply"], origin)
    elif not cols.get("vendor") and origin in ("한국", "본사공급"):
        notes.insert(0, f"{origin} {a.maker}".strip())
    qc = _row_qty_col(ws, row, cs)
    if qc and a.qty is not None:
        W.put(sheet, row, qc, a.qty)
    if a.price:
        hit = PriceHit(a.price, "", "중국 집계표", a.name, 1.0)
    _put_price(W, sheet, row, cols, hit, a.name)
    if a.note:
        notes.append(a.note)
    if notes and cols.get("note"):
        W.put(sheet, row, cols["note"], " / ".join(dict.fromkeys(notes)))


def _place_photo(W, ws, cs, china, opts):
    from . import photo as P
    if opts.photo_mode == "keep":
        return
    data, src = None, ""
    if opts.photo_mode == "custom" and opts.photo_data:
        data, src = opts.photo_data, "직접 올린 사진"
    elif opts.photo_mode == "china" and china.photos:
        idx = opts.photo_index if opts.photo_index is not None else P.product_index(china.photos)
        if idx is not None and 0 <= idx < len(china.photos):
            data, src = china.photos[idx].data, f"소요량 파일 사진 {idx + 1}"
    slot = P.find_slot(ws, cs.header_row)
    if slot is None:
        if data:
            W.log("check", "사진", "", "양식에서 사진 자리를 찾지 못해 넣지 않음 → 직접 넣어 주세요")
        return
    try:
        ok = P.replace(ws, slot, data, fill=opts.photo_fill)
    except Exception as e:
        W.log("check", "사진", "", f"사진을 넣지 못함 ({e}) → 직접 넣어 주세요")
        return
    if data and ok:
        W.log("ok", "사진", src, "양식의 이전 제품 사진을 이 사진으로 교체")
    elif data:
        W.log("check", "사진", "", "사진 자리 크기를 알 수 없어 이전 사진만 지움 → 직접 넣어 주세요")
    else:
        W.log("check", "사진", "", "넣을 사진이 없어 양식의 이전 제품 사진을 지움 → 사진 넣어 주세요")


def _add_report_sheet(wb, lines, china, brand, sheet_name, inputs):
    name = "자동작성_확인"
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name)
    ws["A1"] = "원가계산서 자동작성 결과"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"브랜드: {brand} / 시트: {sheet_name} / 품번: {inputs.style_no} / 중국 집계표: {china.source_name} ({china.product_name})"
    ws["A3"] = "색 표시: 하늘색=자동 기입, 주황=추정 단가(근거는 메모), 노랑=확인필요"
    hdr = ["구분", "분류", "항목", "내용"]
    for i, h in enumerate(hdr, 1):
        c = ws.cell(5, i, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="D9D9D9")
    level_name = {"ok": "완료", "est": "추정", "check": "확인필요", "warn": "주의"}
    order = {"warn": 0, "check": 1, "est": 2, "ok": 3}
    for i, l in enumerate(sorted(lines, key=lambda x: order.get(x.level, 9)), 6):
        ws.cell(i, 1, level_name.get(l.level, l.level))
        ws.cell(i, 2, l.area)
        ws.cell(i, 3, l.item)
        ws.cell(i, 4, l.detail).alignment = Alignment(wrap_text=True)
        if l.level in ("check", "warn"):
            ws.cell(i, 1).fill = FILL_CHECK
        elif l.level == "est":
            ws.cell(i, 1).fill = FILL_EST
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 28
    ws.column_dimensions["D"].width = 90


def _quote_sheet_refs(wb):
    """원단.안감!G23 처럼 특수문자가 있는 시트 참조에 따옴표: 엑셀·리브레오피스 모두 정상."""
    import re
    names = [n for n in wb.sheetnames if re.search(r"[^0-9A-Za-z_가-힣]", n)]
    if not names:
        return
    pats = [(re.compile(r"(?<!['\w.])" + re.escape(n) + r"!"), f"'{n}'!") for n in sorted(names, key=len, reverse=True)]
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("=") and "!" in v:
                    for p, rep in pats:
                        v = p.sub(rep, v)
                    c.value = v


def _strip_links(ws, row):
    """새로 끼운 행에 복사된 다른 시트 참조 수식(요척 연결)은 지운다."""
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row, c).value
        if is_formula(v) and "!" in v:
            ws.cell(row, c).value = None


# ---------------------------------------------------------------------------
def price_preview(china: ChinaSheet, template_dir: str, brand: str, price_book: PriceBook | None,
                  sheet_name: str | None = None):
    """부자재·새 보강재별 단가 찾기 결과 미리보기 (UI 와 AI 단가 고르기용).
    반환: [{name, unit, color, qty, hit(PriceHit|None), candidates:[{id,name,price,vendor,source,score}]}]"""
    prof = profiles.get(brand)
    wb = load_template(template_dir, brand)
    info = T.analyse(wb)
    if not info.cost_sheets:
        return []
    sheet_name = sheet_name if sheet_name in info.cost_sheets else next(iter(info.cost_sheets))
    cs = info.cost_sheets[sheet_name]
    own = PriceBook()
    own.add_template_rows(brand, template_price_rows(wb[sheet_name], cs))
    pb = prof.get("price_brands", [])
    out, cid = [], 0
    names = [(a.name, a.unit, a.color, a.qty) for a in china.accessories]
    names += [(b.title, b.unit, "", None) for b in china.blocks if b.kind == "reinforcement"]
    for name, unit, color, qty in names:
        hit = own.lookup(name, pb, brand, threshold=0.8) or (price_book.lookup(name, pb, brand) if price_book else None)
        cands = []
        for book in (own, price_book):
            if book is None:
                continue
            for s, e in book.candidates(name, pb, brand, limit=6):
                cid += 1
                cands.append({"id": cid, "name": e.name, "price": e.price, "vendor": e.vendor,
                              "source": "단가표" if e.source == "erp" else e.source.replace("template:", "양식:"),
                              "score": round(s, 2)})
        acc = next((a for a in china.accessories if a.name == name), None)
        blk = next((b for b in china.blocks if b.kind == "reinforcement" and b.title == name), None)
        src = acc or blk
        if src is not None and src.origin:
            origin, why = src.origin, "소요량 파일"
        elif acc is not None:
            origin, why = guess_origin(own.lookup(name, pb, brand, threshold=0.8) or hit, brand), "자동"
        else:
            origin, why = "중국", "자동"
        out.append({"name": name, "unit": unit, "color": color, "qty": qty, "hit": hit, "candidates": cands[:8],
                    "origin": origin, "origin_from": why, "maker": src.maker if src is not None else "",
                    "is_acc": acc is not None})
    return out
