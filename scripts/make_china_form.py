"""자재집계표(소요량) 양식 만들기 — 중국 공장 전달용, 한·중 같이 표기.

    python scripts/make_china_form.py            # output/자재집계표_양식.xlsx (빈 양식)
    python scripts/make_china_form.py --example  # + output/자재집계표_예시.xlsx (data/samples 연습 파일 내용으로 채움)

프로그램(costsheet/china.py)이 읽는 위치는 예전 공장 파일과 같다:
  요척 블록  A=자재명, B='규 격', 다음 줄 H=나누는 값, 그다음 I=LOSS, 그다음 J=단위,
             H 열 아래 2줄 '구분'·'생산처' (I:J 값)
  부자재 표  A='품명' B='색상' C 단위 D 소요량 E 단가, F:G 구분, H:I 생산처, J 비고
"""
from __future__ import annotations

import io
import os
import sys

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

FONT = "맑은 고딕"
NAVY = PatternFill("solid", fgColor="1F3864")
SECTION = PatternFill("solid", fgColor="2F5597")
HEAD = PatternFill("solid", fgColor="D9E1F2")
INPUT = PatternFill("solid", fgColor="FFF2CC")
CALC = PatternFill("solid", fgColor="F2F2F2")
RESULT = PatternFill("solid", fgColor="E2EFDA")
thin = Side(style="thin", color="8EA9DB")
med = Side(style="medium", color="1F3864")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

# (종류, 블록 제목 힌트, 부위 줄 수, 나누는 값, LOSS, 단위)
BLOCKS = [
    ("① 가죽 · 겉감  皮料 / 面料", 20, 929, 0, "SF"),
    ("① 가죽 · 겉감  皮料 / 面料", 12, None, 0, "YD"),
    ("② 안감  里布", 12, None, 0, "YD"),
    ("③ 보강재  辅料 (VXP · S/L · 부직포 · 210D …)", 10, None, 0.1, "YD"),
    ("③ 보강재  辅料", 10, None, 0.1, "YD"),
    ("③ 보강재  辅料", 10, None, 0.1, "YD"),
    ("③ 보강재  辅料", 10, None, 0.1, "YD"),
    ("③ 보강재  辅料", 10, None, 0.1, "YD"),
    ("③ 보강재  辅料", 10, None, 0.1, "YD"),
]
ACC_ROWS = 40
# ⑤ 소모·포장: 16개 브랜드 원가서에 늘 있는 항목 (자재집계표에 칸이 없어 이전 제품 값이 남던 것)
CONSUMABLES = ["불박 (로고)  烫金", "재봉사  缝纫线", "본드  胶水", "기리메 (엣지)  油边", "메인라벨  主唛",
               "케어라벨  洗唛", "가격택 세트  吊牌", "택핀  吊粒", "더스트백  防尘袋", "폴리백  胶袋",
               "박스·선화지  纸箱/拷贝纸", "방습제  干燥剂", "자수·프린팅  绣花/印刷", "철형·금형  刀模/模具"]
UNITS = '"EA,M,YD,SF,CM,SET,KG"'


def cell(ws, ref_or_rc, value=None, fill=None, font=None, align=CENTER, border=BOX, fmt=None):
    c = ws[ref_or_rc] if isinstance(ref_or_rc, str) else ws.cell(*ref_or_rc)
    if value is not None:
        c.value = value
    if fill:
        c.fill = fill
    c.font = font or Font(name=FONT, size=10)
    c.alignment = align
    if border:
        c.border = border
    if fmt:
        c.number_format = fmt
    return c


def merge(ws, r1, c1, r2, c2, **kw):
    ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(r, c).border = kw.get("border", BOX)
    return cell(ws, (r1, c1), **kw)


def bold(size=10, color="000000"):
    return Font(name=FONT, size=size, bold=True, color=color)


def build(example=None) -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "자재집계표"
    for col, w in zip("ABCDEFGHIJ", (24, 11, 9, 9, 7, 15, 2, 11, 11, 11)):
        ws.column_dimensions[col].width = w
    ws.sheet_view.showGridLines = False

    dv_unit = DataValidation(type="list", formula1=UNITS, allow_blank=True)
    dv_origin = DataValidation(type="list", formula1='"중국,한국,본사공급"', allow_blank=True, showInputMessage=True,
                               promptTitle="구분 产地", prompt="중국 = 中国材料\n한국 = 韩国材料\n본사공급 = 品牌提供")
    for dv in (dv_unit, dv_origin):
        ws.add_data_validation(dv)

    # ---- 머리 ----
    ws.row_dimensions[1].height = 34
    merge(ws, 1, 1, 1, 10, value="자 재 집 계 표   材 料 汇 总 表", fill=NAVY, font=bold(18, "FFFFFF"))
    merge(ws, 2, 1, 2, 10, value="노란 칸만 입력하세요 · 회색/초록 칸은 자동 계산      只填黄色格子 · 灰色/绿色格子自动计算",
          font=Font(name=FONT, size=9, color="C00000", bold=True), border=None)
    info = [(("브랜드  品牌", "brand"), ("시즌  季节", "season")),
            (("품명  品名", "product"), ("컬러  颜色", "color")),
            (("품번  DESIGN NO#  款号", "design"), ("샘플#  样品号", "sample")),
            (("사이즈 (가로×세로×폭 cm)  尺寸", "size"), ("작성일  日期", "date")),
            (("작성자  制表人", ""), ("확인자  审核", ""))]
    for i, ((l1, k1), (l2, k2)) in enumerate(info):
        r = 3 + i
        ws.row_dimensions[r].height = 24
        ex = example or {}
        cell(ws, (r, 1), l1, fill=HEAD, font=bold(9))
        merge(ws, r, 2, r, 3, value=ex.get(k1) or None, fill=INPUT, align=LEFT)
        merge(ws, r, 4, r, 5, value=l2, fill=HEAD, font=bold(9))
        cell(ws, (r, 6), ex.get(k2) or None, fill=INPUT, align=LEFT)
    merge(ws, 3, 8, 7, 10, value="제품 사진 붙이는 곳\n产品图片", fill=CALC,
          font=Font(name=FONT, size=9, color="808080"))

    r = 9
    titles = []
    ex_blocks = list((example or {}).get("blocks", []))
    for i, (hint, nrows, div, loss, unit) in enumerate(BLOCKS):
        ex = ex_blocks.pop(0) if ex_blocks and _fits(ex_blocks[0], hint) else None
        if i == 0 or BLOCKS[i - 1][0][:1] != hint[:1]:
            ws.row_dimensions[r].height = 22
            merge(ws, r, 1, r, 10, value="■ " + hint, fill=SECTION, font=bold(11, "FFFFFF"), align=LEFT, border=None)
            r += 2
        tr = r
        titles.append(tr)
        last = tr + 1 + max(nrows, len(ex["parts"]) if ex else 0)
        # 제목 줄
        ws.row_dimensions[tr].height = 22
        cell(ws, (tr, 1), ex["title"] if ex else None, fill=INPUT, font=bold(11), align=LEFT,
             border=Border(left=med, right=thin, top=med, bottom=thin))
        merge(ws, tr, 2, tr, 6, value="규 격  规格   ← 왼쪽에 자재명 (폭 포함)  材料名称", fill=HEAD, font=bold(9))
        if not ex:
            ws.cell(tr, 1).comment = Comment("자재명을 적으세요. 예) 소가죽 1.2T / 210D 58\" / VXP 0.4 54\"\n"
                                             "填写材料名称。例) 210D 58\"", "양식")
        # 머리글 줄
        for c, lab in enumerate(("세부명  部位", "단위", "가로 宽\n(cm)", "세로 长\n(cm)", "수량\n数量", "합계  面积"), 1):
            cell(ws, (tr + 1, c), lab, fill=HEAD, font=bold(9))
        ws.row_dimensions[tr + 1].height = 28
        # 부위 줄
        parts = ex["parts"] if ex else []
        for k, rr in enumerate(range(tr + 2, last + 1)):
            p = parts[k] if k < len(parts) else None
            cell(ws, (rr, 1), p.name if p else None, fill=INPUT, align=LEFT)
            cell(ws, (rr, 2), "CM", fill=CALC, font=Font(name=FONT, size=9, color="808080"))
            for c, v in ((3, p.w if p else None), (4, p.h if p else None), (5, p.qty if p else None)):
                cell(ws, (rr, c), v, fill=INPUT, fmt="0.0" if c < 5 else "0")
            cell(ws, (rr, 6), f'=IF(C{rr}="","",C{rr}*D{rr}*E{rr})', fill=CALC, fmt="#,##0")
        # 오른쪽 계산 표
        rows = [("소계  合计", f"=SUM(F{tr + 2}:F{last})", None),
                (ex["divisor_raw"] if ex else div, "NET", f'=IF(OR(H{tr + 1}="",H{tr + 1}=0),"",I{tr}/H{tr + 1})'),
                ("LOSS", ex["loss"] if ex else loss, f'=IF(J{tr + 1}="","",J{tr + 1}*I{tr + 2})'),
                ("소요량  用量", f'=IF(J{tr + 1}="","",J{tr + 1}+J{tr + 2})', ex["unit"] if ex else unit)]
        for k, (h, i_, j) in enumerate(rows):
            rr = tr + k
            if k == 0:
                cell(ws, (rr, 8), h, fill=HEAD, font=bold(9))
                merge(ws, rr, 9, rr, 10, value=i_, fill=CALC, fmt="#,##0")
            elif k == 1:
                c = cell(ws, (rr, 8), h, fill=INPUT, font=bold(10), fmt='"÷ "#,##0')
                c.comment = Comment("나누는 값 除数\n= 폭(inch) × 2.54 × 91.44\n예) 54\" → =54*2.54*91.44\n가죽 皮料 = 929", "양식")
                cell(ws, (rr, 9), i_, fill=HEAD, font=bold(9))
                cell(ws, (rr, 10), j, fill=CALC, fmt="0.000")
            elif k == 2:
                cell(ws, (rr, 8), h, fill=HEAD, font=bold(9))
                cell(ws, (rr, 9), i_, fill=INPUT, fmt="0%")
                cell(ws, (rr, 10), j, fill=CALC, fmt="0.000")
            else:
                cell(ws, (rr, 8), h, fill=RESULT, font=bold(9))
                cell(ws, (rr, 9), i_, fill=RESULT, font=bold(11), fmt="0.000")
                cell(ws, (rr, 10), j, fill=INPUT, font=bold(10))
                dv_unit.add(ws.cell(rr, 10))
        for k, lab in ((4, "구분  产地"), (5, "생산처  厂家"), (6, "컬러  颜色")):
            rr = tr + k
            cell(ws, (rr, 8), lab, fill=HEAD, font=bold(9))
            merge(ws, rr, 9, rr, 10, value=(ex.get({4: "origin", 5: "maker", 6: "color"}[k]) if ex else None), fill=INPUT)
            if k == 4:
                dv_origin.add(ws.cell(rr, 9))
        r = last + 2

    # ---- 부자재 ----
    ws.row_breaks.append(openpyxl.worksheet.pagebreak.Break(id=r - 1))
    ws.row_dimensions[r].height = 22
    merge(ws, r, 1, r, 10, value="■ ④ 부자재  辅料 (지퍼 · 슬라이더 · 장식 · 웨빙 …)", fill=SECTION,
          font=bold(11, "FFFFFF"), align=LEFT, border=None)
    r += 2
    acc = r
    ws.row_dimensions[acc].height = 30
    heads = [(1, 1, "품명  品名"), (2, 2, "색상·도금\n颜色"), (3, 3, "단위\n单位"), (4, 4, "소요량\n用量"),
             (5, 5, "단가\n单价"), (6, 7, "구분  产地"), (8, 9, "생산처  厂家"), (10, 10, "비고  备注")]
    for c1, c2, lab in heads:
        (merge(ws, acc, c1, acc, c2, value=lab, fill=HEAD, font=bold(9)) if c2 > c1
         else cell(ws, (acc, c1), lab, fill=HEAD, font=bold(9)))
    ex_acc = list((example or {}).get("accessories", []))
    for k in range(max(ACC_ROWS, len(ex_acc))):
        rr = acc + 1 + k
        a = ex_acc[k] if k < len(ex_acc) else None
        cell(ws, (rr, 1), a.name if a else None, fill=INPUT, align=LEFT)
        cell(ws, (rr, 2), a.color if a else None, fill=INPUT)
        cell(ws, (rr, 3), a.unit if a else None, fill=INPUT)
        cell(ws, (rr, 4), a.qty if a else None, fill=INPUT, fmt="0.000")
        cell(ws, (rr, 5), a.price if a else None, fill=INPUT, fmt="#,##0.00")
        merge(ws, rr, 6, rr, 7, value=a.origin if a else None, fill=INPUT)
        merge(ws, rr, 8, rr, 9, value=a.maker if a else None, fill=INPUT)
        cell(ws, (rr, 10), a.note if a else None, fill=INPUT)
    end = acc + max(ACC_ROWS, len(ex_acc))
    dv_unit.add(f"C{acc + 1}:C{end}")
    dv_origin.add(f"F{acc + 1}:F{end}")

    # ---- 소모·포장 ----
    r = end + 2
    ws.row_breaks.append(openpyxl.worksheet.pagebreak.Break(id=r - 1))
    ws.row_dimensions[r].height = 22
    merge(ws, r, 1, r, 10, value="■ ⑤ 소모·포장  耗材 / 包装 (불박 · 재봉사 · 라벨 · 택 · 더스트백 · 박스 …)", fill=SECTION,
          font=bold(11, "FFFFFF"), align=LEFT, border=None)
    r += 2
    cons = r
    ws.row_dimensions[cons].height = 30
    heads = [(1, 1, "소모품명  耗材·包装"), (2, 2, "사양\n规格"), (3, 3, "단위\n单位"), (4, 4, "소요량\n用量"),
             (5, 5, "단가\n单价"), (6, 7, "구분  产地"), (8, 9, "생산처  厂家"), (10, 10, "비고  备注")]
    for c1, c2, lab in heads:
        (merge(ws, cons, c1, cons, c2, value=lab, fill=HEAD, font=bold(9)) if c2 > c1
         else cell(ws, (cons, c1), lab, fill=HEAD, font=bold(9)))
    ex_cons = (example or {}).get("consumables", {})
    names = CONSUMABLES + [None] * 6
    for k, nm in enumerate(names):
        rr = cons + 1 + k
        e = ex_cons.get(nm, {}) if nm else {}
        cell(ws, (rr, 1), nm, fill=HEAD if nm else INPUT, align=LEFT, font=Font(name=FONT, size=10, bold=bool(nm)))
        cell(ws, (rr, 2), e.get("spec"), fill=INPUT)
        cell(ws, (rr, 3), e.get("unit"), fill=INPUT)
        cell(ws, (rr, 4), e.get("qty"), fill=INPUT, fmt="0.000")
        cell(ws, (rr, 5), None, fill=INPUT, fmt="#,##0.00")
        merge(ws, rr, 6, rr, 7, value=e.get("origin"), fill=INPUT)
        merge(ws, rr, 8, rr, 9, value=e.get("maker"), fill=INPUT)
        cell(ws, (rr, 10), None, fill=INPUT)
    end = cons + len(names)
    dv_unit.add(f"C{cons + 1}:C{end}")
    dv_origin.add(f"F{cons + 1}:F{end}")

    # ---- 인쇄 ----
    ws.print_area = f"A1:J{end}"
    ws.print_title_rows = "1:2"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.oddFooter.center.text = "&P / &N"
    ws.freeze_panes = "A3"
    _guide(wb)
    return wb


def _fits(blk, hint) -> bool:
    kind = {"①": ("leather", "fabric"), "②": ("lining",), "③": ("reinforcement",)}[hint[:1]]
    return blk["kind"] in kind


def _guide(wb):
    g = wb.create_sheet("작성방법 填写说明")
    g.sheet_view.showGridLines = False
    g.column_dimensions["A"].width = 4
    g.column_dimensions["B"].width = 46
    g.column_dimensions["C"].width = 46
    merge(g, 1, 1, 1, 3, value="작성 방법   填写说明", fill=NAVY, font=bold(16, "FFFFFF"))
    rows = [
        ("1", "노란 칸만 입력합니다. 회색·초록 칸은 자동 계산됩니다.", "只填写黄色格子，灰色/绿色格子自动计算。"),
        ("2", "자재마다 블록 하나: 맨 위 노란 칸에 자재명 (원단은 폭 포함, 예: 210D 58\")", "每种材料一个表格：最上面黄色格子填材料名称（面料包括幅宽，例：210D 58\"）"),
        ("3", "부위별 가로·세로(cm)·수량 입력 → 합계·NET·소요량 자동", "填写各部位的宽、长(cm)和数量 → 自动计算合计、NET、用量"),
        ("4", "나누는 값 = 폭(inch) × 2.54 × 91.44  (가죽은 929)", "除数 = 幅宽(inch) × 2.54 × 91.44（皮料 929）"),
        ("5", "LOSS 는 % 로 입력 (예: 10%)", "LOSS 按百分比填写（例：10%）"),
        ("6", "구분: 중국 자재 = 중국, 한국 자재 = 한국, 브랜드가 주는 자재 = 본사공급 (목록에서 선택)",
         "产地：中国材料选 중국，韩国材料选 한국，品牌提供选 본사공급（下拉选择）"),
        ("7", "생산처: 자재를 사는 업체 이름", "厂家：材料供应商名称"),
        ("8", "부자재는 아래 ④ 표에 한 줄에 하나씩 (색상·도금 같이)", "辅料填写在 ④ 表格，每行一种（包括颜色、电镀）"),
        ("9", "쓰지 않는 블록은 비워 두면 됩니다. 줄이 모자라면 줄 삽입", "不用的表格留空即可。行数不够请插入行"),
        ("10", "제품 사진은 오른쪽 위 회색 칸에 붙여 주세요.", "产品图片贴在右上角灰色格子。"),
        ("11", "⑤ 소모·포장: 이 제품에 쓰는 것만 사양·소요량 입력 (안 쓰면 비움)", "⑤ 耗材/包装：只填写本产品使用的规格和用量（不用的留空）"),
        ("12", "맨 위 기본정보(브랜드·컬러·사이즈·샘플#·시즌)도 꼭 적어 주세요", "请务必填写上方基本信息（品牌、颜色、尺寸、样品号、季节）"),
    ]
    for i, (n, ko, zh) in enumerate(rows):
        r = 3 + i
        g.row_dimensions[r].height = 34
        cell(g, (r, 1), n, fill=HEAD, font=bold(10))
        cell(g, (r, 2), ko, align=LEFT)
        cell(g, (r, 3), zh, align=LEFT)
    r = 3 + len(rows) + 1
    merge(g, r, 1, r, 3, value="칸 색깔   颜色说明", fill=SECTION, font=bold(11, "FFFFFF"))
    for k, (fill, ko, zh) in enumerate(((INPUT, "입력 칸", "填写"), (CALC, "자동 계산", "自动计算"),
                                        (RESULT, "최종 소요량", "最终用量"), (HEAD, "제목", "标题"))):
        cell(g, (r + 1 + k, 1), "", fill=fill)
        cell(g, (r + 1 + k, 2), ko, align=LEFT)
        cell(g, (r + 1 + k, 3), zh, align=LEFT)
    g.sheet_properties.pageSetUpPr.fitToPage = True
    g.page_setup.fitToWidth = 1
    g.page_setup.fitToHeight = 1
    g.page_setup.orientation = "landscape"


def _example():
    from costsheet import china, photo
    src = os.path.join(ROOT, "data", "samples", "중국전달소요량.xlsx")
    cn = china.parse(open(src, "rb").read(), "sample.xlsx")
    raw = openpyxl.load_workbook(src).worksheets[0]
    blocks = []
    for b in cn.blocks:
        blocks.append({"title": b.title, "parts": b.parts, "kind": b.kind, "loss": b.loss or 0,
                       "unit": b.unit, "divisor_raw": raw.cell(b.row + 1, 8).value, "origin": "중국"})
    for a in cn.accessories:
        a.origin = "한국" if a.name.startswith("5#메탈") else "중국"
        a.maker = "(한국업체명)" if a.origin == "한국" else ""
    cons = {CONSUMABLES[0]: {"spec": "금박 로고 (예시)", "unit": "EA", "qty": 1, "origin": "중국"},
            CONSUMABLES[8]: {"spec": "면 40×45 (예시)", "unit": "EA", "qty": 1, "origin": "한국", "maker": "(한국업체명)"}}
    return {"product": cn.product_name, "design": cn.design_no, "date": cn.date, "brand": "BELIER (예시)",
            "color": "BLACK (예시)", "size": "38×28×12 (예시)", "consumables": cons,
            "blocks": blocks, "accessories": cn.accessories, "photo": cn.photos[0] if cn.photos else None}


def main():
    os.makedirs(os.path.join(ROOT, "output"), exist_ok=True)
    out = os.path.join(ROOT, "output", "자재집계표_양식.xlsx")
    build().save(out)
    print(out)
    if "--example" in sys.argv:
        ex = _example()
        wb = build(ex)
        if ex.get("photo") is not None:
            from openpyxl.drawing.image import Image as XLImage
            from PIL import Image as PILImage
            im = PILImage.open(io.BytesIO(ex["photo"].data))
            im.thumbnail((240, 112))
            buf = io.BytesIO()
            im.convert("RGB").save(buf, "JPEG", quality=85)
            buf.seek(0)
            wb.active["H3"].value = None              # 사진이 있으면 안내 글자 지움
            xi = XLImage(buf)
            col = "I" if im.width < 150 else "H"          # 세로 사진은 가운데쯤
            wb.active.add_image(xi, f"{col}3")
        out2 = os.path.join(ROOT, "output", "자재집계표_예시.xlsx")
        wb.save(out2)
        print(out2)


if __name__ == "__main__":
    main()
