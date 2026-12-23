"""부자재 이름 간소화 (사용자 지정 형식, 2026-12-23).

  고발포1T비접착            → 고발포 1T
  10*2T 철오링 니켈사틴     → 철오링 10*2T      (도금 '니켈사틴' 은 따로 → 원가서 비고 칸)
  38타원왈자비죠 흑가랑     → 타원왈자비조 38mm  (도금 '흑가랑')
  고밀도능직30mm L/핑크     → 웨빙 30mm

형식: [종류] [규격]. 업체명·색상·괄호 메모·개발중 같은 말은 빼고, 도금은 plating 으로 따로 돌려준다.
모르는 이름은 억지로 맞추지 않고 '' (빈칸)을 돌려준다 → 사람이 확인.
"""
from __future__ import annotations

import re
from dataclasses import dataclass

# ---------------------------------------------------------------- 공통 정리
NOISE = ["개발중", "개발", "샘플", "소요량착오추가", "추가", "다양", "중국", "외", "신규", "공용", "완성"]
def _load_words() -> list[str]:
    """업체명 등 빼는 말: data/간소화_빼는말.txt (회사 자료라 저장소에 없음)."""
    import os
    p = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "간소화_빼는말.txt")
    try:
        with open(p, encoding="utf-8") as f:
            return [w.strip() for w in f if w.strip() and not w.startswith("#")]
    except OSError:
        return []


VENDORS = _load_words()
VENDORS_RE = "|".join(map(re.escape, sorted(VENDORS, key=len, reverse=True))) or "(?!)"

PLATING = [  # (찾는 말, 표준) — 앞에 있는 것이 먼저
    ("흑니켈", "흑니켈"), ("흑니", "흑니켈"), ("18K", "골드"), ("18k", "골드"), ("14K", "골드"),
    ("14골드", "골드"), ("골드", "골드"), ("금도금", "골드"), ("금가랑", "골드"), ("로듐", "로듐"),
    ("엔틱", "엔틱"), ("앤틱", "엔틱"), ("건메탈", "건메탈"), ("보태가", "보태가"), ("동착", "동착"),
    ("니켈", "니켈"), ("니캘", "니켈"), ("흑무광", "흑무광"), ("흑가랑", "흑니켈"),
]


def _clean(name: str) -> str:
    s = str(name or "").replace("＂", '"').replace("×", "*")
    s = re.sub(r"(?<=\d)\s*[xX]\s*(?=\d)", "*", s)                  # 10x20 → 10*20 (VXP 는 그대로)
    s = re.sub(r"[\(\[（【][^\)\]）】]*[\)\]）】]?", " ", s)          # 괄호 안 메모
    s = re.sub(rf"(?<![가-힣])({VENDORS_RE})(?![가-힣])", " ", s)     # 업체명 (단어로 따로 있을 때)
    for w in NOISE:
        s = re.sub(rf"(?<![가-힣]){w}(?![가-힣])", " ", s)
    return re.sub(r"\s+", " ", s).strip(" -_,.")


def _plating(s: str) -> str:
    for k, v in PLATING:
        if k in s:
            return v
    return ""


PLATING_WORDS = r"흑코팅|코팅|흑진주|진주|흑니켈|흑니|니켈|니캘|니겔|골드|18[Kk]|14[Kk]|금도금|금가랑|흑가랑|로듐|엔틱|앤틱|건메탈|보태가|동착|흑무광|무광|사틴|가랑|유광|바렐"


def _plating_text(s: str) -> str:
    """도금을 적힌 그대로: '니켈사틴', '보태가흑무광', '18K골드사틴' …"""
    out = []
    for tok in re.split(r"[\s,]+", s):
        if re.search(PLATING_WORDS, tok):
            m = re.search(rf"(?:{PLATING_WORDS})[가-힣A-Za-z0-9]*", tok)
            if m:
                t = m.group(0)
                for v in sorted(VENDORS, key=len, reverse=True):   # 붙어 있는 업체명 떼기
                    if len(t) > len(v) and t.endswith(v):
                        t = t[:-len(v)]
                        break
                out.append(t)
    return " ".join(dict.fromkeys(out))


def _strip_plating(s: str) -> str:
    toks = []
    for tok in s.split():
        m = re.search(rf"(?:{PLATING_WORDS})", tok)
        if m:
            tok = tok[:m.start()]
        if tok:
            toks.append(tok)
    return " ".join(toks)


def _num(t: str, with_t: bool = False) -> str:
    """두께: S/L 등은 '0.4', '1.0' (T 없이). 고발포만 '1T', '1.25T' (사용자 지정)."""
    try:
        f = float(t)
    except ValueError:
        return t
    if with_t:
        return (str(int(f)) if f == int(f) else f"{f:g}") + "T"
    return f"{f:.1f}" if f == int(f) else f"{f:g}"


def _thick(s: str, with_t: bool = False) -> str:
    """두께: 0.4mm, 1T, 1.0T, 0.6 … (인치·가로세로 숫자는 제외)."""
    s2 = re.sub(r"\d+\s*(인치|\")", " ", s)
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:mm|MM|T|t)(?![a-zA-Z])", s2)
    if not m:
        m = re.search(r"(?<![\d*])(\d\.\d+)(?![\d*])", s2)
    return _num(m.group(1), with_t) if m else ""


def _size(s: str) -> str:
    """장식 크기: '10*2T' → '10', '8*7' → '8*7', '25mm' → '25'."""
    m = re.search(r"(\d+(?:\.\d+)?)\s*\*\s*(\d+(?:\.\d+)?)(\s*[Tt])?(?:\s*\*\s*(\d+(?:\.\d+)?)\s*[Tt]?)?", s)
    if m:
        a, b, t = m.group(1), m.group(2), m.group(3)
        if t or float(b) < 4:           # 10*2T, 10*1.6 → 두께는 뺀다
            return _num_int(a)
        return f"{_num_int(a)}*{_num_int(b)}"
    m = re.search(r"(?<![\d.#])(\d{1,3}(?:\.\d)?)\s*(?:mm|MM|미리)?(?![\d.]|\s*[Tt수#])", s)
    return _num_int(m.group(1)) if m else ""


def _num_int(t: str) -> str:
    f = float(t)
    return str(int(f)) if f == int(f) else f"{f:g}"


# ---------------------------------------------------------------- 보강재
REINF = [  # (정규식, 표준 이름)
    (r"S\s*/\s*L|스폰지\s*라텍스", "S/L"),
    (r"L\s*/\s*B|살라만더", "L/B"),
    (r"V\.?\s*X\.?\s*P", "VXP"),
    (r"\bB\s*/?\s*T\b", "BT"),
    (r"K\s*-?\s*530", "K530"),
    (r"K\s*-?\s*520", "K520"),
    (r"고발포", "고발포"),
    (r"고밀도\s*부직포", "고밀도부직포"),
    (r"부직포", "부직포"),
    (r"EVA", "EVA"),
    (r"토이론", "토이론"),
    (r"토프론", "토프론"),
    (r"퀼트|솜", "퀼트"),
    (r"아스테이지|투명\s*필름|PVC\s*필름", "아스테이지"),
    (r"연근\s*호스", "연근호스"),
    (r"연질\s*호스", "연질호스"),
    (r"철심", "철심"),
    (r"삐삐선", "삐삐선"),
    (r"보루", "보루"),
    (r"420\s*D", "420D"),
    (r"210\s*D", "210D"),
    (r"옥스포드", "옥스포드"),
]


def _reinforcement(s: str) -> str:
    for pat, std in REINF:
        if re.search(pat, s, re.I):
            if std in ("부직포", "고밀도부직포"):
                m = re.search(r"(\d+)\s*[gG]", s)
                return f"{std} {m.group(1)}G" if m else std
            if std == "퀼트":
                m = re.search(r"(\d+)\s*온스", s)
                return f"퀼트 {m.group(1)}온스" if m else "퀼트"
            if std in ("연근호스", "연질호스", "철심", "삐삐선"):
                m = re.search(r"(\d+(?:\.\d+)?)\s*mm", s, re.I)
                return f"{std} {m.group(1)}mm" if m else std
            if std in ("K530", "K520", "420D", "210D", "옥스포드", "보루"):
                return std
            t = _thick(s, with_t=(std == "고발포"))
            return f"{std} {t}" if t else std
    return ""


# ---------------------------------------------------------------- 지퍼
def _zipper(s: str, raw: str = "") -> str:
    u = s.upper()
    ru = (raw or s).upper()
    m = re.search(r"#\s*(\d+)|(\d+)\s*#|(\d+)\s*호|YKK\s*(\d)|(?<!\d)(\d)(?:SG|YN|DWN|CN|SR|WN|DFNT)", u)
    no = next((g for g in (m.groups() if m else ()) if g), "")
    if re.search(r"상지|하지", s) or (re.search(r"도메|도매", s) and no and not re.search(r"까시|가시", s)):
        part = "지퍼도메"
    elif re.search(r"SLIDER|슬라이더|바디|N/S|M/S", u):
        part = "슬라이더"
    elif re.search(r"ZIPPER|지퍼|N/Z|P/Z", u) or re.search(r"\d(SG|YN|DWN|CN|WN)", u):
        part = "지퍼"
    else:
        return ""
    if re.search(r"비슬론|P/Z", u):
        mat = "비슬론"
    elif "메탈룩스" in s:
        mat = "메탈룩스"
    elif re.search(r"금속|메탈|METAL|M/S|\dSG|\dYN|\dDWN|\dWN|\dSR|외날|양날", u):
        mat = "금속"
    elif re.search(r"나일론|나이론|N/Z|N/S|\dCN|DFNT", u):
        mat = "나일론"
    else:
        mat = ""
    out = [f"#{no}" if no else "", mat, part]
    if "리버스" in s or "역" in s:
        out.insert(2, "리버스")
    if "YKK" in ru:
        out.append("YKK")
    if part == "지퍼":
        if re.search(r"2\s*WAY|투웨이|양방향", ru):
            out.append("2WAY")
        elif re.search(r"1\s*WAY|원웨이", ru):
            out.append("1WAY")
    return " ".join(x for x in out if x)


# ---------------------------------------------------------------- 장식
DECO = [  # (정규식, 표준 이름) — 긴 말 먼저
    (r"풀러|플러", "풀러"),
    (r"까시|가시메", "가시메"),
    (r"사각\s*링|각링|링\s*호크", "사각링"),
    (r"왈자|비죠", "왈자"),
    (r"고발", "고발"),
    (r"끝쇠", "끝쇠"),
    (r"투터치", "투터치"),
    (r"리벳", "리벳"),
    (r"단추", "단추"),
    (r"가락지", "가락지"),
    (r"호크", "호크"),
    (r"라벨|와펜|와팬", "라벨"),
    (r"각\s*디링|사각\s*디링|오각디링", "각디링"),
    (r"D\s*링|디링|D-?RING", "디링"),
    (r"오링|O\s*링|O-?RING|U링", "오링"),
    (r"개고리|스넵\s*훅|스냅\s*훅|훅크", "개고리"),
    (r"하도메|하도매", "하도메"),
    (r"도메|도매|아일렛", "도메"),
    (r"반구", "반구"),
    (r"면도칼|레지", "레지"),
    (r"버클", "버클"),
    (r"숨은\s*자석|자석", "자석"),
    (r"링\s*스넵|스넵|스냅|똑딱", "스냅"),
    (r"와샤|와셔", "와샤"),
    (r"히네리|뺑뺑이|턴락", "히네리"),
    (r"조리개|졸이개|스토퍼", "조리개"),
    (r"체인", "체인"),
    (r"징|스터드", "징"),
    (r"로고\s*장식|앞장식|장식|스카시|명판", "장식"),
]


SIZE_RE = r"\d+(?:\.\d+)?(?:\s*\*\s*\d+(?:\.\d+)?)*\s*(?:mm|MM|T|t|미리)?"
FIX_WORD = [("비죠", "비조"), ("하도매", "하도메"), ("도매", "도메"), ("숨운", "숨은"), ("자석자석", "자석")]


def _size_text(s: str) -> str:
    """크기를 적힌 그대로: '10*2T', '20*10*3T', '38' → '38mm'."""
    for m in re.finditer(SIZE_RE, s):
        t = re.sub(r"\s+", "", m.group(0)).replace("MM", "mm").replace("미리", "mm").replace("t", "T")
        if not re.search(r"\d", t):
            continue
        before = s[max(0, m.start() - 1):m.start()]
        if "*" not in t and float(re.match(r"[\d.]+", t).group(0)) > 300:
            continue
        if before in ("#",) or re.match(r"[A-Za-z]", before) or re.match(r"\d+\s*(수|#|호|[gG]|온스|cm|CM|M\b)", s[m.start():m.end() + 3]):
            continue
        if not re.search(r"(mm|T)$", t) and "*" not in t:
            t += "mm"
        return _order_size(t)
    return ""


def _order_size(t: str) -> str:
    """'2*10' → '10*2T', '10*3' → '10*3T': 두께(3 이하)는 뒤로, T 붙임. 이미 T·mm 있거나 셋이면 그대로."""
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\*(\d+(?:\.\d+)?)", t)
    if not m:
        return t
    a, b = float(m.group(1)), float(m.group(2))
    if a <= 3 < b:
        return f"{m.group(2)}*{m.group(1)}T"
    if b <= 3 < a:
        return f"{m.group(1)}*{m.group(2)}T"
    return t


def _deco(s: str) -> str:
    s = _strip_plating(s)
    for pat, std in DECO:
        m = re.search(pat, s, re.I)
        if m:
            # 매칭된 말이 들어 있는 낱말을 적힌 그대로 쓴다 (앞의 숫자·크기는 떼어 냄)
            st = s.rfind(" ", 0, m.start()) + 1
            en = s.find(" ", m.end())
            tok = s[st:en if en != -1 else len(s)]
            word = re.sub(rf"^{SIZE_RE}", "", tok).strip("-_,.*+ ")
            word = re.sub(r"[^가-힣A-Za-z/]+$", "", word) or std
            for a_, b_ in FIX_WORD:
                word = word.replace(a_, b_)
            if len(word) > 2 and word.endswith("만"):
                word = word[:-1]
            size = _size_text(s)
            if not size:
                n = re.search(r"#\s*(\d+)|(\d+)\s*#|(\d+)\s*호", s)
                if n:
                    size = "#" + next(g for g in n.groups() if g)
            return " ".join(x for x in (word, size) if x)
    return ""


# ---------------------------------------------------------------- 웨빙·기타 끈
TAPE = [
    (r"E\s*/?\s*L\s*밴드|E\s*/?\s*BAND|고무\s*밴드", "고무밴드"),
    (r"웨빙|능직|삼중직|도복", "웨빙"),
    (r"랍빠|랍바|바인딩", "랍빠"),
    (r"벨크로|밸크로|V\s*/?\s*TAPE|V\s*테이프", "벨크로"),
    (r"밴드", "고무밴드"),
    (r"스트링|STRING|S\s*/\s*T|노비끼|끈", "끈"),
]


def _tape(s: str) -> str:
    for pat, std in TAPE:
        if re.search(pat, s, re.I):
            m = re.search(r"(\d+)\s*(?:mm|MM|미리)?(?![\d.]|\s*[gG수:])", s)
            w = m.group(1) if m and 3 <= int(m.group(1)) <= 100 else ""
            return f"{std} {w}mm" if w else std
    return ""


# ---------------------------------------------------------------- 진입점
@dataclass
class Simple:
    name: str          # 간소화 이름 ('' = 모름 → 확인필요)
    kind: str          # 보강재 / 지퍼 / 장식 / 웨빙 / 재봉사 / ''
    plating: str = ""  # 도금 (적힌 그대로) → 원가서 비고 칸


def simplify(name: str, category: str = "") -> Simple:
    raw = str(name or "")
    s = _clean(raw)
    cat = (category or "").split("/")[0].strip()
    order = {"보강재": ("보강재", "지퍼", "장식", "웨빙"), "지퍼": ("지퍼", "장식", "보강재", "웨빙"),
             "장식": ("지퍼", "장식", "웨빙", "보강재"), "기타": ("보강재", "웨빙", "장식", "지퍼")}
    funcs = {"보강재": _reinforcement, "지퍼": _zipper, "장식": _deco, "웨빙": _tape}
    if cat in ("재봉사",) or re.search(r"재봉사|세라필", s):
        m = re.search(r"(\d+)\s*수", s)
        return Simple(f"재봉사 {m.group(1)}수" if m else "재봉사", "재봉사")
    if re.search(r"소탕비|염색비|도금비|운임|운송|택배", s):
        return Simple("", "")                      # 비용 항목: 부자재 아님
    if cat in ("지퍼", "장식") and re.search(r"#\s*\d|\d\s*#|신주", s):
        s = re.sub(r"S\s*/\s*L", " 슬라이더 ", s)    # 지퍼 쪽 'S/L' = 슬라이더
    pl = _plating_text(s)
    if cat == "장식" and re.search(r"풀러|플러", s) and not re.search(r"슬라이더|SLIDER", s, re.I):
        return Simple(_deco(s), "장식", pl)
    for k in order.get(cat, ("보강재", "지퍼", "장식", "웨빙")):
        v = funcs[k](s, raw) if k == "지퍼" else funcs[k](s)
        if v:
            return Simple(v, k, pl if k in ("지퍼", "장식") else "")
    return Simple("", "")
