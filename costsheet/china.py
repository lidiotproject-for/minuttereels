"""중국 공장 자재집계표(单用量表格) 읽기.

블록 구조 (소요량_작업규칙_학습정리.md 4장):
    제목행   A=자재명  B='규 격'  H='소계'   I=SUM(F..)
    +1행     A='세부명' …          H=나누는 값  I='NET'  J=NET
    +2행     (데이터)              H='LOSS'  I=로스율  J=LOSS
    +3행     (데이터)              H='소요량' I=소요량  J=단위
아래쪽 부자재 표: A='품명' B='색상' C='단위' D='소요량' E='단가'
"""
from __future__ import annotations

import io
from dataclasses import dataclass, field

import openpyxl

from . import rules
from .util import eval_simple, is_number, norm, to_float


@dataclass
class Part:
    name: str
    w: float
    h: float
    qty: float

    @property
    def area(self) -> float:
        return self.w * self.h * self.qty


@dataclass
class Block:
    title: str
    divisor: float | None
    loss: float | None
    unit: str
    parts: list[Part] = field(default_factory=list)
    row: int = 0                      # 원본 제목 행 (보고용)
    kind: str = ""                    # leather / lining / fabric / reinforcement
    key: rules.MatKey | None = None   # 보강재 키
    origin: str = ""                  # 소요량 파일 '구분' 칸: 중국 / 한국 / 본사공급 (없으면 빈칸)
    maker: str = ""                   # 소요량 파일 '생산처' 칸
    color: str = ""                   # 소요량 파일 '컬러' 칸 (요척 블록)

    @property
    def total_area(self) -> float:
        return sum(p.area for p in self.parts)

    def net(self, divisor: float | None = None, allowance: float = 0.0) -> float | None:
        d = divisor or self.divisor
        if not d:
            return None
        area = sum((p.w + allowance) * (p.h + allowance) * p.qty for p in self.parts)
        return area / d


@dataclass
class Accessory:
    name: str
    color: str
    unit: str
    qty: float | None
    price: float | None
    note: str = ""
    row: int = 0
    origin: str = ""                  # 소요량 파일 '구분' 칸: 중국 / 한국 / 본사공급 (없으면 빈칸)
    maker: str = ""                   # 소요량 파일 '생산처' 칸


@dataclass
class ChinaSheet:
    product_name: str = ""
    design_no: str = ""
    date: str = ""
    brand: str = ""
    color: str = ""
    size: str = ""
    sample_no: str = ""
    season: str = ""
    blocks: list[Block] = field(default_factory=list)
    accessories: list[Accessory] = field(default_factory=list)
    consumables: list[Accessory] = field(default_factory=list)   # ⑤ 소모·포장 (color 칸 = 사양)
    warnings: list[str] = field(default_factory=list)
    source_name: str = ""
    photos: list = field(default_factory=list)      # photo.Photo, 위쪽부터


def classify_block(b: Block) -> None:
    t = b.title or ""
    key = rules.material_key(t)
    if b.divisor and abs(b.divisor - 929) < 1 or norm(b.unit) in ("SF", "S/F") or rules.has_any(t, ["가죽", "레더", "스웨이드"]):
        b.kind = "leather"
    elif rules.has_any(t, rules.LINING_WORDS):
        b.kind = "lining"
    elif key is not None:
        b.kind = "reinforcement"
        b.key = key
    else:
        b.kind = "fabric"


INFO_LABELS = ("품명", "品名", "DESIGNNO", "款号", "작성일", "日期", "브랜드", "品牌", "컬러", "颜色", "사이즈", "尺寸",
               "샘플", "样品", "시즌", "季节", "작성자", "制表人", "확인자", "审核")


def _header_value(ws, label_words) -> str:
    for row in ws.iter_rows(min_row=1, max_row=8):
        for c in row:
            if c.value and any(w in norm(c.value) for w in label_words):
                for k in range(1, 4):
                    v = ws.cell(c.row, c.column + k).value
                    if v not in (None, ""):
                        if any(w in norm(v) for w in INFO_LABELS):   # 값이 비어 옆 칸 제목을 읽지 않게
                            break
                        return str(v).strip()
    return ""


ORIGIN_LABELS = ("구분", "원산지", "产地", "生产地", "中国/韩国", "구분(중국/한국)")
MAKER_LABELS = ("생산처", "업체", "공급처", "供应商", "工厂", "生产厂家")


def norm_origin(v) -> str:
    """'중국'·'中国'·'CN' → 중국, '한국'·'한국'·'韩国'·'KR' → 한국, 그 밖은 빈칸."""
    t = norm(v).upper()
    if not t:
        return ""
    if any(k in t for k in ("본사", "总部", "品牌提供", "HQ")):
        return "본사공급"
    if any(k in t for k in ("중국", "中国", "CHINA", "CN", "중")):
        return "중국"
    if any(k in t for k in ("한국", "국내", "韩国", "韓國", "KOREA", "KR", "국")):
        return "한국"
    return ""


def _label_is(v, labels) -> bool:
    t = norm(v)
    return bool(t) and any(t.startswith(norm(x)) for x in labels)


def parse(src, filename: str = "") -> ChinaSheet:
    """src: 파일 경로 또는 bytes."""
    if isinstance(src, (bytes, bytearray)):
        src = io.BytesIO(src)
    wb = openpyxl.load_workbook(src, data_only=False)
    ws = wb.worksheets[0]
    out = ChinaSheet(source_name=filename)
    try:
        from . import photo as _photo
        out.photos = _photo.extract(ws)
    except Exception as e:  # 사진 문제로 전체가 멈추지 않게
        out.warnings.append(f"사진을 읽지 못함: {e}")
    out.product_name = _header_value(ws, ["품명", "品名"])
    out.design_no = _header_value(ws, ["DESIGNNO", "款号"])
    out.date = _header_value(ws, ["작성일"])
    out.brand = _header_value(ws, ["브랜드", "品牌"])
    out.color = _header_value(ws, ["컬러", "颜色"])
    out.size = _header_value(ws, ["사이즈", "尺寸"])
    out.sample_no = _header_value(ws, ["샘플", "样品"])
    out.season = _header_value(ws, ["시즌", "季节"])

    max_row = ws.max_row
    titles = [r for r in range(1, max_row + 1)
              if norm(ws.cell(r, 2).value).startswith(("규격", "规格")) and ws.cell(r, 1).value]
    acc_header = cons_header = None
    for r in range(1, max_row + 1):
        a, b = norm(ws.cell(r, 1).value), norm(ws.cell(r, 2).value)
        if acc_header is None and a.startswith(("품명", "品名")) and b.startswith(("색상", "颜色")):
            acc_header = r
        elif a.startswith(("소모품", "耗材", "포장", "包装")) and b.startswith(("사양", "规格")):
            cons_header = r

    for i, tr in enumerate(titles):
        nxt = titles[i + 1] if i + 1 < len(titles) else (acc_header or max_row + 1)
        divisor = eval_simple(ws.cell(tr + 1, 8).value)
        loss = to_float(ws.cell(tr + 2, 9).value)
        unit = str(ws.cell(tr + 3, 10).value or "").strip()
        blk = Block(title=str(ws.cell(tr, 1).value).strip(), divisor=divisor, loss=loss, unit=unit, row=tr)
        # 블록 오른쪽 K·L 칸: '구분' 중국/한국, '생산처' (양식에 추가한 칸, 없으면 그냥 넘어감)
        # 위치: 오른쪽 소계·NET·LOSS·소요량 표 아래 줄(H='구분' I=값) 또는 예전 K·L 칸
        seen_o = seen_m = False          # 처음 나온 칸만 (뒤에 비어 있는 블록의 칸은 무시)
        for rr in range(tr, nxt):
            for c in (8, 11, 12, 13):
                lab, val = ws.cell(rr, c).value, ws.cell(rr, c + 1).value
                if not seen_o and _label_is(lab, ORIGIN_LABELS):
                    blk.origin, seen_o = norm_origin(val), True
                elif not seen_m and _label_is(lab, MAKER_LABELS):
                    blk.maker, seen_m = str(val or "").strip(), True
                elif not blk.color and _label_is(lab, ("컬러", "颜色")) and val:
                    blk.color = str(val).strip()
        for r in range(tr + 2, nxt):
            name = ws.cell(r, 1).value
            w, h, q = ws.cell(r, 3).value, ws.cell(r, 4).value, ws.cell(r, 5).value
            if norm(name).startswith(("세부명", "部位", "소계", "■", "※")):
                continue
            if not (is_number(w) and is_number(h)):
                if name and str(name).strip():
                    out.warnings.append(f"{blk.title} {r}행 '{name}': 가로/세로 숫자 없음 → 제외")
                continue
            q = float(q) if is_number(q) else 1.0
            blk.parts.append(Part(str(name or "").strip(), float(w), float(h), q))
        if divisor is None:
            out.warnings.append(f"{blk.title}: 나누는 값을 읽지 못함 (H{tr + 1})")
        classify_block(blk)
        if blk.parts:
            out.blocks.append(blk)

    if acc_header:
        out.accessories = _item_table(ws, acc_header, (cons_header if cons_header and cons_header > acc_header else max_row + 1))
    if cons_header:
        end = acc_header if acc_header and acc_header > cons_header else max_row + 1
        out.consumables = _item_table(ws, cons_header, end)
    return out


def _item_table(ws, header: int, end: int) -> list[Accessory]:
    """부자재 표 / 소모·포장 표: A 품명, B 색상(사양), C 단위, D 소요량, E 단가, 구분·생산처·비고는 머리글로 찾음."""
    o_col = m_col = n_col = None
    for c in range(6, ws.max_column + 1):
        h = ws.cell(header, c).value
        if o_col is None and _label_is(h, ORIGIN_LABELS):
            o_col = c
        elif m_col is None and _label_is(h, MAKER_LABELS):
            m_col = c
        elif n_col is None and _label_is(h, ("비고", "备注")):
            n_col = c
    if n_col is None and 6 not in (o_col, m_col):
        n_col = 6
    items = []
    for r in range(header + 1, end):
        name = ws.cell(r, 1).value
        if not name or not str(name).strip() or norm(name).startswith(("■", "※")):
            continue
        note = ws.cell(r, n_col).value if n_col else None
        items.append(Accessory(
            name=str(name).strip(),
            color=str(ws.cell(r, 2).value or "").strip(),
            unit=str(ws.cell(r, 3).value or "").strip(),
            qty=to_float(ws.cell(r, 4).value),
            price=to_float(ws.cell(r, 5).value),
            note=str(note).strip() if note else "",
            row=r,
            origin=norm_origin(ws.cell(r, o_col).value) if o_col else "",
            maker=str(ws.cell(r, m_col).value or "").strip() if m_col else "",
        ))
    return items
