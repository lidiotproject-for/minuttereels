"""원가계산서 자동 작성 — 웹 화면 (Streamlit).

실행: streamlit run app.py   (윈도우는 실행.bat 더블클릭)
"""
from __future__ import annotations

import datetime as dt
import os

import pandas as pd
import streamlit as st

from costsheet import ai, china as china_mod, generator as G, prices, profiles, recalc, rules
from costsheet.china import Accessory
import costsheet as _engine
if (not hasattr(_engine, "read_version")) or _engine.LOADED_VERSION != _engine.read_version():
    # 실행 중에 프로그램 파일이 바뀜 → 계산 부분은 예전 것이 메모리에 남아 있음
    st.warning("프로그램이 새 버전으로 바뀌었습니다. **검은 창을 닫고 바탕화면 아이콘으로 다시 켜 주세요.**")
    st.stop()

BASE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(BASE, "data")
TEMPLATE_DIR = os.path.join(DATA, "templates")
PRICE_FILE = os.path.join(DATA, "원부자재단가표.xlsx")
OUT_DIR = os.path.join(BASE, "output")


def desktop_dir() -> str | None:
    """윈도우 바탕화면 폴더 (OneDrive 로 옮겨진 바탕화면도 찾음)."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders") as k:
            p = os.path.expandvars(winreg.QueryValueEx(k, "Desktop")[0])
            if os.path.isdir(p):
                return p
    except Exception:
        pass
    p = os.path.join(os.path.expanduser("~"), "Desktop")
    return p if os.path.isdir(p) else None


def save_dir() -> str:
    d = desktop_dir()
    return os.path.join(d, "원가계산서 결과") if d else OUT_DIR


def free_path(folder: str, filename: str) -> str:
    """같은 이름 파일이 있으면 덮어쓰지 않고 (2), (3) … 을 붙인다."""
    base, ext = os.path.splitext(filename)
    path, n = os.path.join(folder, filename), 2
    while os.path.exists(path):
        path, n = os.path.join(folder, f"{base} ({n}){ext}"), n + 1
    return path

KIND_KO = {"leather": "가죽", "lining": "안감", "fabric": "원단", "reinforcement": "보강재"}
KO_KIND = {v: k for k, v in KIND_KO.items()}

st.set_page_config(page_title="원가계산서 자동 작성", page_icon="📄", layout="wide")


@st.cache_resource(show_spinner="단가 자료 읽는 중…")
def load_price_book(template_dir: str, price_file: str, stamp: float):
    return prices.build_global_book(template_dir, price_file if os.path.exists(price_file) else None)


@st.cache_data(show_spinner=False)
def sheet_names_cached(template_dir: str, brand: str, stamp: float):
    return G.cost_sheet_names(template_dir, brand)


def file_stamp(*paths):
    t = 0.0
    for p in paths:
        if os.path.isdir(p):
            for f in os.listdir(p):
                t = max(t, os.path.getmtime(os.path.join(p, f)))
        elif os.path.exists(p):
            t = max(t, os.path.getmtime(p))
    return t


# ---------------------------------------------------------------------------
st.title("📄 원가계산서 자동 작성")
st.caption("중국 소요량 파일(자재집계표) → 브랜드별 원가계산서 엑셀")

with st.sidebar:
    st.header("설정")
    try:
        _ver = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "VERSION"), encoding="utf-8").read().strip()
        st.caption(f"프로그램 버전 v{_ver} (실행할 때 자동 업데이트)")
    except OSError:
        pass
    st.caption(f"완성 파일 저장: {save_dir()}")
    if not os.path.isdir(TEMPLATE_DIR) or not G.list_brands(TEMPLATE_DIR):
        st.error(f"브랜드 양식 폴더가 비어 있습니다:\n{TEMPLATE_DIR}")
        st.stop()
    st.write(f"브랜드 양식 {len(G.list_brands(TEMPLATE_DIR))}개")
    st.write("단가표: " + ("✅ 있음" if os.path.exists(PRICE_FILE) else "⚠️ 없음 (양식 단가만 사용)"))
    opt_rule = st.checkbox("보강재 기준표 적용 (나누는 값 교체 + 가로·세로 1.5cm 여유)", value=True,
                           help="소요량_작업규칙 2·3장: 420D 9290, VXP 8590, S/L 12077, 부직포 8825 …")
    opt_color = st.checkbox("고친 칸 색 표시", value=True)
    opt_simple = st.checkbox("부자재 이름 간소화 (예: 철오링 10*2T, 도금은 비고 칸)", value=True,
                             help="업체명·색상·괄호 메모를 빼고 짧게 씁니다. 자동으로 못 줄이는 이름은 원래 이름 그대로 둡니다.")
    with st.expander("중국 업체 목록 (구분 자동 판단용)"):
        st.caption("여기 적은 업체로 쓰던 자재는 '중국'으로 구분합니다. 한 줄에 하나.")
        _cv = st.text_area("중국 업체", "\n".join(G.china_vendors()), height=100, label_visibility="collapsed")
        if st.button("업체 목록 저장"):
            G.save_china_vendors(_cv.splitlines())
            st.success("저장했습니다.")
            st.rerun()
    has_lo = recalc.find_soffice() is not None
    opt_recalc = st.checkbox("계산값까지 저장 (LibreOffice)", value=has_lo, disabled=not has_lo,
                             help="미리보기·카톡에서 합계가 빈칸으로 보이지 않게 합니다." if has_lo else "LibreOffice 가 설치되어 있지 않습니다.")
    ai_ok, ai_msg = ai.available()
    st.divider()
    st.subheader("AI 도우미 (Claude)")
    if ai_ok:
        st.success("사용 가능")
        if ai.saved_key() and st.button("저장된 API 키 지우기"):
            ai.delete_key()
            st.rerun()
    else:
        st.info(ai_msg)
        new_key = st.text_input("API 키 (sk-ant-...)", type="password",
                                help="platform.claude.com → API Keys 에서 만든 키. 이 PC에만 저장됩니다.")
        if st.button("키 저장"):
            if new_key.strip().startswith("sk-ant-"):
                ai.save_key(new_key)
                st.rerun()
            else:
                st.error("키는 sk-ant- 로 시작해야 합니다.")

book = load_price_book(TEMPLATE_DIR, PRICE_FILE, file_stamp(TEMPLATE_DIR, PRICE_FILE))

# ---------------------------------------------------------------------------
st.subheader("① 중국 소요량 파일")
up = st.file_uploader("자재집계표 엑셀 (单用量表格)", type=["xlsx"])
if not up:
    st.info("중국에서 받은 소요량 파일을 올려 주세요.")
    st.stop()

if st.session_state.get("upload_name") != up.name or st.session_state.get("upload_size") != up.size:
    st.session_state.upload_name, st.session_state.upload_size = up.name, up.size
    st.session_state.china = china_mod.parse(up.getvalue(), up.name)
    for k in ("result", "ai_picks", "review", "preview"):
        st.session_state.pop(k, None)
cn: china_mod.ChinaSheet = st.session_state.china

c1, c2, c3 = st.columns(3)
c1.metric("품명", cn.product_name or "-")
c2.metric("요척 블록", len(cn.blocks))
c3.metric("부자재", len(cn.accessories))
for w in cn.warnings:
    st.warning(w)

st.markdown("**요척 블록** — 종류가 틀리면 고쳐 주세요.")
rows = []
for b in cn.blocks:
    std_div = None
    if b.key is not None:
        std_div = rules.standard_divisor(b.key)[0]
    net_std = b.net(std_div, 1.5) if (std_div and opt_rule) else None
    rows.append({
        "자재": b.title, "종류": KIND_KO.get(b.kind, b.kind), "부위 수": len(b.parts),
        "공장 나누는 값": round(b.divisor or 0, 1), "공장 NET": round(b.net() or 0, 3),
        "기준표 NET": f"{net_std:.3f}".rstrip("0").rstrip(".") if net_std else "", "단위": b.unit,
    })
edited_blocks = st.data_editor(
    pd.DataFrame(rows), hide_index=True, use_container_width=True,
    column_config={"종류": st.column_config.SelectboxColumn(options=list(KO_KIND))},
    disabled=["자재", "부위 수", "공장 나누는 값", "공장 NET", "기준표 NET", "단위"], key="blocks_editor",
)
for b, (_, r) in zip(cn.blocks, edited_blocks.iterrows()):
    new_kind = KO_KIND.get(r["종류"], b.kind)
    if new_kind != b.kind:
        b.kind = new_kind
        if new_kind == "reinforcement" and b.key is None:
            b.key = rules.material_key(b.title) or rules.MatKey(b.title)

with st.expander(f"부자재 {len(cn.accessories)}개 (고칠 수 있음)", expanded=False):
    acc_df = pd.DataFrame([{"품명": a.name, "색상": a.color, "단위": a.unit, "소요량": a.qty, "단가": a.price, "비고": a.note}
                           for a in cn.accessories])
    acc_edit = st.data_editor(acc_df, num_rows="dynamic", hide_index=True, use_container_width=True, key="acc_editor")
    cn.accessories = [Accessory(str(r["품명"]).strip(), str(r["색상"] or ""), str(r["단위"] or ""),
                                float(r["소요량"]) if pd.notna(r["소요량"]) else None,
                                float(r["단가"]) if pd.notna(r["단가"]) else None, str(r["비고"] or ""))
                      for _, r in acc_edit.iterrows() if str(r["품명"] or "").strip() and str(r["품명"]) != "None"]

# 제품 사진 -------------------------------------------------------------------
st.markdown("**제품 사진** — 원가서 오른쪽 위 사진 자리에 들어갑니다 (양식에 있던 이전 제품 사진은 지워짐)")
from costsheet import photo as photo_mod
if st.session_state.get("thumbs_for") != st.session_state.upload_name:
    st.session_state.thumbs = [p.thumbnail() for p in cn.photos]
    st.session_state.thumbs_for = st.session_state.upload_name
guess = photo_mod.product_index(cn.photos)
if cn.photos:
    tcols = st.columns(6)
    for i, th in enumerate(st.session_state.thumbs[:6]):
        tcols[i].image(th, caption=f"사진 {i + 1}" + (" (제품 사진으로 추정)" if i == guess else ""), width=150)
photo_choices = [f"사진 {i + 1}" for i in range(len(cn.photos))] + ["다른 사진 올리기", "사진 넣지 않음"]
pc = st.radio("넣을 사진", photo_choices, index=guess if guess is not None else len(photo_choices) - 2,
              horizontal=True, key="photo_choice")
photo_upload = None
if pc == "다른 사진 올리기":
    photo_upload = st.file_uploader("사진 파일 (jpg, png)", type=["jpg", "jpeg", "png"], key="photo_upload")
photo_fill = st.radio("사진 맞추기", ["전체 보이기", "크게 (가장자리 잘라서 채우기)"], horizontal=True, key="photo_fit") != "전체 보이기"
if not cn.photos:
    st.caption("소요량 파일에 사진이 없습니다. '다른 사진 올리기'로 넣을 수 있습니다.")

# ---------------------------------------------------------------------------
st.subheader("② 브랜드 · 품번")
brands = G.list_brands(TEMPLATE_DIR)
cA, cB = st.columns(2)
def _brand_guess(text):
    t = str(text or "").upper().replace(" ", "")
    if not t:
        return 0
    for i, b in enumerate(brands):
        names = {b.upper().replace(" ", ""), str(profiles.get(b)["display"]).upper().replace(" ", "")}
        if any(n and (n in t or t in n) for n in names):
            return i
    return 0


brand = cA.selectbox("브랜드", brands, index=_brand_guess(cn.brand), format_func=lambda b: profiles.get(b)["display"],
                     help="자재집계표에 브랜드가 적혀 있으면 자동으로 골라집니다.")
sheets = sheet_names_cached(TEMPLATE_DIR, brand, file_stamp(os.path.join(TEMPLATE_DIR, f"{brand}.xlsx")))
sheet = cB.selectbox("기준 원가서 시트", sheets, help="양식에 원가서 시트가 여러 개면 기준으로 쓸 시트를 고르세요.") if len(sheets) > 1 else (sheets[0] if sheets else None)

c1, c2, c3 = st.columns(3)
style_no = c1.text_input("품번 (스타일#) *", value=cn.design_no)
sample_no = c2.text_input("샘플#", value=cn.sample_no)
product_name = c3.text_input("품명", value=cn.product_name)
c4, c5 = st.columns(2)
season = c4.text_input("시즌 (비우면 양식 값 유지)", value=cn.season)
date = c5.date_input("작성일", value=dt.date.today())

# ---------------------------------------------------------------------------
st.subheader("③ 단가 확인")
key_prev = (brand, sheet, tuple(a.name for a in cn.accessories), tuple(b.title for b in cn.blocks))
if st.session_state.get("preview_key") != key_prev:
    st.session_state.preview = G.price_preview(cn, TEMPLATE_DIR, brand, book, sheet)
    st.session_state.preview_key = key_prev
    st.session_state.pop("ai_picks", None)
preview = st.session_state.preview
picks: dict = st.session_state.get("ai_picks", {})

prev_rows = []
for p in preview:
    h = p["hit"]
    pk = picks.get(p["name"])
    prev_rows.append({
        "구분": p.get("origin", "중국"),
        "자재": p["name"] + ("" if p.get("is_acc") else " (보강재)"),
        "생산처": p.get("maker", ""),
        "구분 근거": p.get("origin_from", ""),
        "규칙 단가": f"{h.price:,.2f}".rstrip("0").rstrip(".") if h and h.price is not None else "",
        "근거": h.describe() if h else "못 찾음",
        "AI 단가": f'{pk["candidate"]["price"]:,.2f}'.rstrip("0").rstrip(".") if pk and pk["candidate"] and pk["candidate"].get("price") is not None else "",
        "AI 근거": (f"{pk['candidate']['name']} — {pk['reason']}" if pk and pk["candidate"] else (pk["reason"] if pk else "")),
    })
st.caption("**구분**: 중국 자재 / 한국 자재. 틀리면 칸을 눌러 바꾸세요. "
           "(소요량 파일 '구분' 칸에 적혀 있으면 그 값, 없으면 자동: 같은 브랜드 양식에서 한국 업체로 쓰던 자재면 한국, 아니면 중국)")
prev_edit = st.data_editor(
    pd.DataFrame(prev_rows), hide_index=True, use_container_width=True, key=f"prev_editor_{hash(key_prev)}",
    column_config={"구분": st.column_config.SelectboxColumn(options=["중국", "한국", "본사공급"], width="small")},
    disabled=["자재", "생산처", "구분 근거", "규칙 단가", "근거", "AI 단가", "AI 근거"],
)
origins = {str(r["자재"]).removesuffix(" (보강재)"): r["구분"] for _, r in prev_edit.iterrows() if r["구분"] in ("중국", "한국", "본사공급")}
missing = [p for p in preview if p["hit"] is None]
cA, cB = st.columns([1, 3])
if cA.button(f"🤖 AI로 못 찾은 단가 고르기 ({len(missing)}개)", disabled=not (ai_ok and missing)):
    items = [{"name": p["name"], "unit": p["unit"], "color": p["color"]} for p in missing]
    cands = {p["name"]: p["candidates"] for p in missing}
    with st.spinner("Claude가 단가 후보를 비교하는 중…"):
        res, err = ai.call_safely(ai.pick_prices, items, cands)
    if err:
        st.error(err)
    else:
        st.session_state.ai_picks = {r["item"]: r for r in res}
        st.rerun()
use_ai = cB.checkbox("AI가 고른 단가를 원가서에 넣기 (주황색 '추정'으로 표시)", value=bool(picks))

# ---------------------------------------------------------------------------
st.subheader("④ 원가계산서 만들기")
if st.button("📥 원가계산서 만들기", type="primary", disabled=not style_no.strip()):
    ai_price_picks = {}
    if use_ai:
        for name, pk in picks.items():
            c = pk.get("candidate")
            if c:
                ai_price_picks[name] = (c["price"], "", f"AI: {c['name']} ({c['source']})")
    if pc == "사진 넣지 않음":
        p_mode, p_idx, p_data = "none", None, None
    elif pc == "다른 사진 올리기":
        p_mode, p_idx, p_data = ("custom", None, photo_upload.getvalue()) if photo_upload else ("none", None, None)
    else:
        p_mode, p_idx, p_data = "china", photo_choices.index(pc), None
    opts = G.Options(apply_reinforcement_rule=opt_rule, color_cells=opt_color, ai_price_picks=ai_price_picks,
                     photo_mode=p_mode, photo_index=p_idx, photo_data=p_data, photo_fill=photo_fill,
                     simple_names=opt_simple, origins=origins)
    inputs = G.Inputs(style_no=style_no.strip(), sample_no=sample_no.strip(), product_name=product_name.strip(),
                      season=season.strip(), date=date)
    with st.spinner("작성 중…"):
        res = G.generate(cn, TEMPLATE_DIR, brand, inputs, book, sheet, opts)
        data, msg = (recalc.recalc_xlsx(res.xlsx) if opt_recalc else (res.xlsx, "엑셀에서 열면 자동 계산됩니다."))
    saved = None
    for folder in (save_dir(), OUT_DIR):
        try:
            os.makedirs(folder, exist_ok=True)
            out_path = free_path(folder, res.filename)
            with open(out_path, "wb") as f:
                f.write(data)
            saved = out_path
            break
        except OSError:
            continue
    st.session_state.result = (res, data, msg, saved)
    st.session_state.pop("review", None)
if not style_no.strip():
    st.caption("품번을 넣어야 만들 수 있습니다.")

if "result" in st.session_state:
    res, data, msg, saved = st.session_state.result
    st.success(f"완성: {res.filename}")
    st.caption(msg + (f" · 저장 위치: {saved}" if saved else " · 파일을 저장하지 못했습니다 (아래 버튼으로 받으세요)."))
    if saved and hasattr(os, "startfile") and st.button("📂 저장 폴더 열기"):
        os.startfile(os.path.dirname(saved))
    st.download_button("⬇️ 엑셀 받기", data, file_name=res.filename,
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
    c1, c2, c3 = st.columns(3)
    c1.metric("확인필요", sum(1 for l in res.lines if l.level in ("check", "warn")))
    c2.metric("추정 단가", sum(1 for l in res.lines if l.level == "est"))
    c3.metric("자동 완료", sum(1 for l in res.lines if l.level == "ok"))
    lv = {"warn": "⚠️ 주의", "check": "🟨 확인필요", "est": "🟧 추정", "ok": "✅ 완료"}
    order = {"warn": 0, "check": 1, "est": 2, "ok": 3}
    st.dataframe(pd.DataFrame([{"구분": lv.get(l.level, l.level), "분류": l.area, "항목": l.item, "내용": l.detail}
                               for l in sorted(res.lines, key=lambda x: order.get(x.level, 9))]),
                 hide_index=True, use_container_width=True, height=420)

    if st.button("🤖 AI 검토 받기", disabled=not ai_ok):
        ctx = [f"브랜드: {res.summary['brand']} / 시트: {res.summary['sheet']} / 품명: {cn.product_name}",
               "## 중국 집계표 요척"]
        for b in cn.blocks:
            ctx.append(f"- {b.title} ({KIND_KO.get(b.kind)}): 부위 {len(b.parts)}개, 공장 NET {b.net() or 0:.3f} {b.unit}, 공장 LOSS {b.loss}")
        ctx.append("## 중국 집계표 부자재")
        for a in cn.accessories:
            ctx.append(f"- {a.name} / {a.color} / {a.qty} {a.unit}")
        ctx.append("## 자동 작성 기록")
        for l in res.lines:
            ctx.append(f"- [{l.level}] {l.area} | {l.item} | {l.detail}")
        with st.spinner("Claude가 검토하는 중…"):
            rv, err = ai.call_safely(ai.review, "\n".join(ctx))
        if err:
            st.error(err)
        else:
            st.session_state.review = rv
    if "review" in st.session_state:
        rv = st.session_state.review
        st.markdown(f"**AI 검토 요약:** {rv.get('summary', '')}")
        icon = {"중요": "🔴", "확인필요": "🟡", "참고": "🔵"}
        for it in rv.get("issues", []):
            st.markdown(f"{icon.get(it['level'], '•')} **{it['item']}** — {it['message']}")
        st.caption("AI 검토는 참고용입니다. 최종 확인은 엑셀에서 해 주세요.")
