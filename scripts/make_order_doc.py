"""부자재·장식 넣는 순서 정리표 (rules.ACC_ORDER 그대로) → output/부자재_장식_순서규칙.xlsx

    python scripts/make_order_doc.py
"""
import os
import sys

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from costsheet import read_version, rules  # noqa: E402

F = "맑은 고딕"
NAVY = PatternFill("solid", fgColor="1F3864")
SEC = PatternFill("solid", fgColor="D9E1F2")
t = Side(style="thin", color="8EA9DB")
B = Border(left=t, right=t, top=t, bottom=t)
C = Alignment(horizontal="center", vertical="center", wrap_text=True)
L = Alignment(vertical="center", wrap_text=True, indent=1)

WORDS = {  # 사람이 읽는 말 (정규식 대신)
    "로고·장식": "로고, 장식, 참, 뺑뺑이, 명판, 라벨, 와펜", "개고리": "개고리, 훅, HOOK",
    "디링": "디링, D링, 각디링, 각D링", "오링": "오링, O링, 키링", "사각링": "사각링, 각링",
    "왈자비조": "왈자, 비죠, 비조", "버클": "버클, BUCKLE", "스냅": "스냅, 스넵, 똑딱", "자석": "자석",
    "히네리": "히네리, 턴락", "레지·조리개": "레지, 면도칼, 조리개, 졸이개, 스토퍼",
    "도메·가시메": "하도메, 아일렛, 가시메, 도메, 리벳", "속고발": "속고발, 고발, 반구", "기타 장식": "위에 없는 장식",
    "지퍼": "지퍼, ZIPPER", "슬라이더": "슬라이더, SLIDER", "풀러": "풀러, 플러, PULLER",
    "치절·도메": "치절, 상지, 하지, 지퍼도메 (#3·#5 도메)", "웨빙": "웨빙, 능직, WEBBING",
    "랍빠": "랍빠, 바인딩, 바이어스", "루프": "루프", "밴드": "밴드, E/L", "벨크로": "벨크로, V/TAPE", "끈": "끈, 스트링",
}
EXAMPLE = ["면도말발장식 34mm", "오링개고리 5*25mm", "철오링 10*2T", "버클C 20mm", "볼록가시메 8mm", "볼록가시메 5mm",
           "#3 금속 지퍼 1WAY", "#5 금속 지퍼 2WAY", "#5 금속 지퍼 1WAY", "#3 금속 슬라이더", "#5 금속 슬라이더",
           "#3 지퍼도메", "#5 지퍼도메", "#5 지퍼도메"]


def group(rank):
    return "장식" if rank < 50 else ("지퍼" if rank < 60 else "웨빙류")


def band(ws, r, text):
    ws.merge_cells(f"A{r}:E{r}")
    c = ws[f"A{r}"]
    c.value = text
    c.font = Font(name=F, bold=True, size=12, color="FFFFFF")
    c.fill = NAVY
    ws.row_dimensions[r].height = 22


def main():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "부자재 순서"
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCDE", (8, 12, 16, 46, 28)):
        ws.column_dimensions[col].width = w
    ws.merge_cells("A1:E1")
    ws["A1"] = f"부자재 · 장식 넣는 순서 (원가계산서)   v{read_version()}"
    ws["A1"].font = Font(name=F, bold=True, size=15, color="FFFFFF")
    ws["A1"].fill = NAVY
    ws["A1"].alignment = C
    ws.row_dimensions[1].height = 32
    ws.merge_cells("A2:E2")
    ws["A2"] = "이름에 아래 낱말이 들어 있으면 그 종류로 봅니다. 두 종류가 다 들어 있으면 먼저 정해 둔 쪽 (예: 오링개고리 → 개고리)"
    ws["A2"].font = Font(name=F, size=9, color="C00000")
    r = 4
    for i, h in enumerate(["순서", "묶음", "종류", "이렇게 적힌 것", "같은 종류끼리"], 1):
        c = ws.cell(r, i, h)
        c.font = Font(name=F, bold=True, color="FFFFFF")
        c.fill = NAVY
        c.alignment = C
        c.border = B
    items = sorted([(k, lab) for k, _, lab in rules.ACC_ORDER] + [(49, "기타 장식")])
    for n, (rank, label) in enumerate(items, 1):
        r += 1
        same = "작은 호수 먼저 (#3 → #5)" if 50 <= rank <= 53 else ("큰 치수 먼저 (25mm → 10mm)" if rank < 50 else "소요량 파일 순서")
        for i, v in enumerate([n, group(rank), label, WORDS.get(label, ""), same], 1):
            c = ws.cell(r, i, v)
            c.font = Font(name=F, size=10, bold=(i == 3))
            c.border = B
            c.alignment = C if i <= 3 else L
            if i == 2:
                c.fill = SEC
    r += 2
    band(ws, r, "브랜드 양식에 따라")
    for txt in ["구분 칸 없는 양식 (APC·벨리에·디파운드·이스트엔드·이렙·홈쇼핑·인사일런스·오프화이트·플랫폼·트리마치·번크): "
                "안감 아래 한곳에 장식 → 지퍼 → 웨빙류, 그 아래 보강재",
                "지퍼/장식/웨빙 구분 칸 있는 양식 (아떼·닥스 남/여·헤지스·질): 칸마다 따로. "
                "장식 칸은 슬라이더 → 풀러 → 나머지 장식 순 (양식이 원래 그렇게 되어 있음)",
                "부자재 칸이 보강재 위·아래로 흩어진 양식: 장식·지퍼가 가장 많은 한 덩어리에만 넣고, 모자라면 그 끝에 줄 추가"]:
        r += 1
        ws.merge_cells(f"A{r}:E{r}")
        c = ws[f"A{r}"]
        c.value = "• " + txt
        c.font = Font(name=F, size=10)
        c.alignment = L
        ws.row_dimensions[r].height = 30
    r += 2
    band(ws, r, "실제 파일(하푸문 게더 호보M) 적용 예 — 벨리에 양식")
    for i, e in enumerate(EXAMPLE, 1):
        r += 1
        rank, lab = rules.accessory_rank(e)
        ws.merge_cells(f"D{r}:E{r}")
        for k, v in enumerate([i, group(rank), lab, e], 1):
            c = ws.cell(r, k, v)
            c.alignment = C if k < 4 else L
            c.font = Font(name=F, size=10)
        for k in range(1, 6):
            ws.cell(r, k).border = B
    r += 2
    ws.merge_cells(f"A{r}:E{r}")
    ws[f"A{r}"] = "순서를 바꾸려면 Claude 에게 \"자석을 버클 앞으로 바꿔줘\" 처럼 말하면 됩니다."
    ws[f"A{r}"].font = Font(name=F, size=9, color="808080")
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    out = os.path.join(ROOT, "output", "부자재_장식_순서규칙.xlsx")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    wb.save(out)
    print(out)


if __name__ == "__main__":
    main()
