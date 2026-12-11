"""단가 찾기.

우선순위
 1) 고른 브랜드 양식에 이미 있는 같은 자재의 단가 (중국 조달 단가)
 2) 다른 브랜드 양식에 있는 같은 자재의 단가
 3) 원부자재단가표(ERP 구매현황) — 같은 브랜드 우선, 가장 많이 쓰인 단가
찾은 단가는 모두 '추정'으로 표시하고 근거(어디서 찾았는지)를 남긴다.
"""
from __future__ import annotations

import collections
import difflib
import glob
import os
import warnings
from dataclasses import dataclass, field

import openpyxl

from . import rules
from .util import is_number, norm


@dataclass
class PriceEntry:
    name: str
    price: float
    vendor: str = ""
    unit: str = ""
    source: str = ""        # 'template:HAZZYS' / 'erp'
    brand: str = ""
    count: int = 1
    key: str = field(default="", repr=False)


@dataclass
class PriceHit:
    price: float | None
    vendor: str
    source: str
    matched: str
    score: float

    def describe(self) -> str:
        src = {"erp": "단가표"}.get(self.source, self.source.replace("template:", "양식:"))
        return f"{src} '{self.matched}' ({self.score:.0%})"


class PriceBook:
    def __init__(self):
        self.entries: list[PriceEntry] = []

    # ------------------------------------------------------------------ 적재
    def add_template_rows(self, brand: str, rows: list[dict]):
        for r in rows:
            if r.get("price") and r.get("name"):
                e = PriceEntry(r["name"], float(r["price"]), r.get("vendor", ""), r.get("unit", ""),
                               f"template:{brand}", brand)
                e.key = rules.text_key(e.name)
                self.entries.append(e)

    def load_erp(self, path: str):
        if not path or not os.path.exists(path):
            return
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb["구매현황내역"] if "구매현황내역" in wb.sheetnames else wb.worksheets[0]
        agg: dict[tuple, collections.Counter] = collections.defaultdict(collections.Counter)
        vendors: dict[tuple, str] = {}
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or len(row) < 4:
                continue
            code, name, price, vendor = row[0], row[1], row[2], row[3]
            cat = row[5] if len(row) > 5 else ""
            brand = row[6] if len(row) > 6 else ""
            if not name or not is_number(price) or price <= 0:
                continue
            k = (str(name).strip(), str(brand or ""))
            agg[k][float(price)] += 1
            vendors[k] = str(vendor or "")
        for (name, brand), cnt in agg.items():
            price, n = cnt.most_common(1)[0]
            e = PriceEntry(name, price, vendors[(name, brand)], "", "erp", brand, n)
            e.key = rules.text_key(name)
            self.entries.append(e)

    # ------------------------------------------------------------------ 찾기
    def candidates(self, name: str, brand_names=(), template_brand: str = "", limit: int = 8):
        qk = rules.text_key(name)
        qsz = rules.size_tokens(name)
        qmat = rules.material_key(name)
        out = []
        for e in self.entries:
            if qmat is not None:
                emat = rules.material_key(e.name)
                if emat is None or not rules.keys_match(qmat, emat):
                    continue
            if rules.conflicts(name, e.name):
                continue
            esz = rules.size_tokens(e.name)
            if qsz and esz and not (qsz <= esz or esz <= qsz):
                continue
            score = difflib.SequenceMatcher(None, qk, e.key).ratio()
            if qmat is not None:
                score = max(score, 0.75)
            if e.source == f"template:{template_brand}":
                score += 0.15
            elif e.source.startswith("template:"):
                score += 0.08
            elif e.brand and e.brand in brand_names:
                score += 0.05
            out.append((min(score, 1.0), e))
        out.sort(key=lambda x: (-x[0], -x[1].count))
        # 같은 이름·단가 중복 제거
        seen, uniq = set(), []
        for s, e in out:
            k = (e.name, e.price, e.source)
            if k in seen:
                continue
            seen.add(k)
            uniq.append((s, e))
            if len(uniq) >= limit:
                break
        return uniq

    def lookup(self, name: str, brand_names=(), template_brand: str = "", threshold: float = 0.72) -> PriceHit | None:
        c = self.candidates(name, brand_names, template_brand, limit=1)
        if not c or c[0][0] < threshold:
            return None
        s, e = c[0]
        return PriceHit(e.price, e.vendor, e.source, e.name, s)


def template_price_rows(ws, cs) -> list[dict]:
    """원가서 표에서 (이름, 단가, 업체, 단위) 뽑기."""
    out = []
    cols = cs.cols
    for r in cs.rows:
        if r.category not in ("accessory", "reinforcement", "consumable"):
            continue
        price = ws.cell(r.row, cols["price"]).value if cols.get("price") else None
        if not is_number(price) or price <= 0:
            continue
        out.append({
            "name": r.name,
            "price": price,
            "vendor": str(ws.cell(r.row, cols["vendor"]).value or "") if cols.get("vendor") else "",
            "unit": str(ws.cell(r.row, cols["unit"]).value or "") if cols.get("unit") else "",
        })
    return out


def build_global_book(template_dir: str, erp_path: str | None) -> PriceBook:
    """모든 브랜드 양식 + 단가표로 단가책 만들기."""
    from . import template as T
    book = PriceBook()
    for f in sorted(glob.glob(os.path.join(template_dir, "*.xlsx"))):
        brand = os.path.splitext(os.path.basename(f))[0]
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                wb = openpyxl.load_workbook(f)
            info = T.analyse(wb)
            for name, cs in info.cost_sheets.items():
                book.add_template_rows(brand, template_price_rows(wb[name], cs))
        except Exception:
            continue
    if erp_path:
        book.load_erp(erp_path)
    return book
