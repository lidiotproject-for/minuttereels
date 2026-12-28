"""자재 분류와 보강재 기준표 (소요량_작업규칙_학습정리.md 2·3장)."""
from __future__ import annotations

import re
from dataclasses import dataclass

from .util import norm

# ---------------------------------------------------------------------------
# 보강재 나누는 값 기준표 (2장). 순서 중요: 앞에 있는 규칙이 먼저 맞음.
# (종류키, 찾는 정규식, 나누는 값, LOSS 기본값 또는 None)
# ---------------------------------------------------------------------------
REINFORCEMENT_TABLE: list[tuple[str, str, float, float | None]] = [
    ("420D", r"420D|420\s*보강", 9290, None),
    ("210D", r"210D", 12540, None),
    ("옥스포드", r"옥스(포드|퍼드)|OXFORD", 12540, None),
    ("마이크로", r"마이크로|초첸", 11148, None),
    ("토이론", r"토이론", 9140, None),
    ("토프론", r"토프론", 9290, None),
    ("EVA", r"E\.?V\.?A", 9290, None),
    ("고발포", r"고발포", 9290, None),
    ("고밀도부직포", r"고밀도\s*부직포", 9290, None),
    ("LB", r"L/?B(?![A-Z])|엘비", 8820, None),
    ("퀼트", r"퀼트|퀼팅", 9754, None),
    ("투명필름", r"투명\s*필름|필름", 5000, None),
    ("VXP", r"VXP|V\.X\.P", 8590, None),
    ("SL", r"S/L|(?<![A-Z])SL(?![A-Z])|에스엘", 12077, None),
    ("부직포", r"부직포", 8825, None),
    ("K530", r"K-?5[23]0", 8360, None),
    ("자보루", r"자보루", 11618, 0.2),
    ("BT", r"B/T|(?<![A-Z])BT(?![A-Z])", 10200, None),
    ("메쉬", r"메쉬|매쉬|망사|MESH", 0, None),        # 기준표에 없음 → 공장 값 유지
    ("하이파론", r"하이파론", 0, None),               # 기준표에 없음 → 공장 값 유지
    ("미야비에", r"미야비에", 0, None),               # 기준표에 없음 → 공장 값 유지
]

# 원가서에서 손대지 않는 소모재 (양식 값 그대로 유지)
CONSUMABLE_WORDS = [
    "불박", "재봉사", "세라필", "기리메", "투명액", "택핀", "택SET", "택 SET", "가격택", "선화지",
    "박스", "BOX", "폴리백", "포리백", "테이프", "철형", "금형", "본드", "방습제", "더스트백",
    "포장", "라벨", "LABEL", "TAG", "간지", "보루지", "개발제작", "검사", "멤브렌", "솜",
    "로고자수", "자수", "네임택", "인쇄",
]

LEATHER_WORDS = ["가죽", "레더", "스웨이드", "양피", "우피", "소가죽", "스프리트", "스플릿", "램터치", "오일풀업", "PU"]
LINING_WORDS = ["안감", "우라", "RFID"]
FABRIC_WORDS = ["원단", "캔버스", "트윌", "나일론원단", "콤비", "데님", "자카드", "인터록", "폴리"]


@dataclass(frozen=True)
class MatKey:
    kind: str          # 보강재 종류키 (VXP, SL, 부직포 …)
    spec: str = ""     # 두께/중량 (0.6, 1.0, 100G, 3T …)
    special: bool = False   # 특수/양면 S/L 여부

    def label(self) -> str:
        s = self.kind
        if self.spec:
            s += f" {self.spec}"
        if self.special:
            s += " (특수/양면)"
        return s


def _spec_of(kind: str, text: str) -> str:
    t = text.upper().replace(" ", "")
    # 인치 폭(54", 58")은 규격이 아님 → 제거
    t = re.sub(r"\d{2}(\"|”|''|INCH)", "", t)
    if kind == "부직포":
        m = re.search(r"(\d{2,3})\s*G", t) or re.search(r"부직포(\d{2,3})|(\d{2,3})부직포", t)
        if m and m.lastindex and m.lastindex > 1:
            return f"{m.group(1) or m.group(2)}G"
        return f"{m.group(1)}G" if m else ""
    if kind in ("토이론", "EVA"):
        m = re.search(r"(\d+(?:\.\d+)?)\s*(?:T|MM)", t) or re.search(r"(\d+\.\d+)", t)
        return f"{float(m.group(1)):g}T" if m else ""
    if kind in ("420D", "210D", "옥스포드", "토프론", "퀼트", "자보루", "메쉬", "하이파론", "미야비에", "마이크로"):
        return ""
    if kind == "K530":
        m = re.search(r"K-?(5[23]0)", t)
        return f"K{m.group(1)}" if m else ""
    # 두께형: 0.6mm, 0.6T, VXP0.4, 1.0, 1.2MM
    m = re.search(r"(\d+\.\d+|\d+)\s*(MM|T)(?![A-Z])", t)
    if not m:
        m = re.search(r"(\d+\.\d+)", t)
    if not m:
        return ""
    val = float(m.group(1))
    if val >= 10:   # 0.6mm 형식만 의미 있음
        return ""
    return f"{val:.1f}"


def material_key(*texts: str) -> MatKey | None:
    """자재명(여러 칸 글자 합침)에서 보강재 키를 뽑는다. 보강재가 아니면 None."""
    text = " ".join(str(t) for t in texts if t)
    if not text.strip():
        return None
    up = text.upper()
    for kind, pat, _div, _loss in REINFORCEMENT_TABLE:
        if re.search(pat, up):
            if kind == "SL" and "부직포" in up:
                continue
            spec = _spec_of(kind, text)
            special = bool(re.search(r"특수|양면", text)) if kind == "SL" else False
            return MatKey(kind, spec, special)
    return None


def standard_divisor(key: MatKey) -> tuple[float | None, float | None]:
    """기준표 나누는 값·LOSS. 기준표에 없는 자재면 (None, None)."""
    for kind, _pat, div, loss in REINFORCEMENT_TABLE:
        if kind == key.kind:
            return (div or None), loss
    return None, None


def is_consumable(name: str) -> bool:
    up = str(name or "").upper()
    return any(w.upper() in up for w in CONSUMABLE_WORDS)


def has_any(text: str, words) -> bool:
    up = str(text or "").upper()
    return any(w.upper() in up for w in words)


def accessory_group(name: str) -> str:
    """부자재 묶음: zipper / webbing / hardware."""
    up = str(name or "").upper()
    if re.search(r"지퍼|ZIP|치절|도메|슬라이더|SLIDER|풀러|플러", up):
        return "zipper"
    if re.search(r"웨빙|WEBBING|랍빠|루프|밴드|BAND|벨크로|바이어스|끈|고무|테이프|스트랩|PP|P\.P|E/L", up):
        return "webbing"
    return "hardware"


def zipper_or_slider(name: str) -> str:
    up = str(name or "").upper()
    if re.search(r"슬라이더|SLIDER|풀러|플러", up):
        return "hardware_zip"   # 지퍼 묶음 안이지만 장식(EA)으로 두는 양식이 많음
    return "zipper"


def keys_match(a: MatKey, b: MatKey, strict: bool = True) -> bool:
    if a.kind != b.kind:
        return False
    if not strict:
        return True
    if a.spec and b.spec and a.spec != b.spec:
        return False
    if a.kind == "SL" and a.special != b.special:
        return False
    return (a.spec == b.spec) or not (a.spec and b.spec)


def text_key(name: str) -> str:
    """부자재 이름 비교용 정규화: 동의어 통일."""
    s = norm(name)
    reps = [
        ("ZIPPER", "지퍼"), ("SLIDER", "슬라이더"), ("스라이더", "슬라이더"), ("금속", "메탈"),
        ("METAL", "메탈"), ("NYLON", "나일론"), ("NY", "나일론"), ("오링", "O링"), ("D링", "디링"),
        ("왈자비죠", "비죠"), ("자비죠", "비죠"), ("개고리", "개고리"), ("EA", ""),
    ]
    for a, b in reps:
        s = s.replace(a, b)
    s = re.sub(r"#(\d)", r"\1#", s)    # '#5' → '5#'
    return s


def size_tokens(name: str) -> set[str]:
    """크기 표기(25MM, 5#, 2*10 …) 모음: 이게 다르면 다른 자재."""
    s = text_key(name)
    toks = set(re.findall(r"\d+(?:\.\d+)?MM", s))
    toks |= set(re.findall(r"\d#", s))
    toks |= set(re.findall(r"\d+\*\d+", s))
    return toks


MATERIAL_WORDS = {
    "메탈": ["메탈", "금속", "METAL"],
    "나일론": ["나일론", "NYLON", "리버스"],
    "비슬론": ["비슬론", "VISLON"],
    "플라스틱": ["플라스틱", "P/L", "PL "],
}


def material_words(name: str) -> set[str]:
    up = " " + str(name or "").upper() + " "
    return {k for k, ws in MATERIAL_WORDS.items() if any(w in up for w in ws)}


def conflicts(a: str, b: str) -> bool:
    """두 부자재 이름이 재질·WAY 가 달라 같은 자재일 수 없으면 True."""
    ma, mb = material_words(a), material_words(b)
    if ma and mb and not (ma & mb):
        return True
    wa = set(re.findall(r"([12])\s*WAY", str(a).upper()))
    wb = set(re.findall(r"([12])\s*WAY", str(b).upper()))
    if wa and wb and wa != wb:
        return True
    return False


# ---------------------------------------------------------------------------
# 부자재 넣는 순서 (16개 양식에서 정리, 2026-12-23)
#   장식(로고장식 → 고리류 → 스냅·자석 → 도메류 → 속고발) → 지퍼(지퍼 → 슬라이더 → 풀러 → 치절·도메) → 웨빙류
#   같은 종류 안: 지퍼·슬라이더는 #3 → #5 (작은 호수 먼저), 장식은 큰 치수 먼저, 나머지는 중국 파일 순서.
ACC_ORDER = [  # (순위, 정규식, 이름) — 위에서부터 먼저 맞는 것
    (53, r"치절|상지|하지|지퍼\s*도메|\d\s*#\s*도메|#\s*\d\s*도메|도메\s*\(", "치절·도메"),
    (50, r"지퍼|ZIPPER|N/Z|P/Z", "지퍼"),
    (51, r"슬라이더|SLIDER|S/L\s*\+|N/S|M/S", "슬라이더"),
    (52, r"풀러|플러|PULLER", "풀러"),
    (10, r"로고|장식|참|뺑뺑이|명판|라벨|와펜", "로고·장식"),
    (20, r"개고리|훅|HOOK", "개고리"),
    (21, r"각\s*D\s*링|각\s*디링|D\s*링|디링", "디링"),
    (22, r"오링|O\s*링|키링", "오링"),
    (23, r"사각\s*링|각링", "사각링"),
    (24, r"왈자|비죠|비조", "왈자비조"),
    (25, r"버클|BUCKLE", "버클"),
    (30, r"스냅|스넵|똑딱", "스냅"),
    (31, r"자석", "자석"),
    (32, r"히네리|턴락", "히네리"),
    (33, r"레지|면도칼|조리개|졸이개|스토퍼", "레지·조리개"),
    (40, r"하도메|아일렛|가시메|도메|리벳", "도메·가시메"),
    (45, r"속고발|고발|반구", "속고발"),
    (60, r"웨빙|능직|WEBBING", "웨빙"),
    (61, r"랍빠|바인딩|바이어스", "랍빠"),
    (62, r"루프", "루프"),
    (63, r"밴드|BAND|E/L", "밴드"),
    (64, r"벨크로|V\s*/?\s*TAPE", "벨크로"),
    (65, r"끈|스트링|STRING", "끈"),
]


def accessory_rank(name: str) -> tuple[int, str]:
    up = str(name or "").upper()
    for rank, pat, label in ACC_ORDER:
        if re.search(pat, up, re.I):
            return rank, label
    return 49, "기타 장식"


def accessory_order_key(name: str, index: int = 0, group: str = "") -> tuple:
    """정렬 키: (종류 순위, 크기, 중국 파일 순서).
    지퍼/장식 구분 칸이 있는 양식(LF 계열)의 '장식' 묶음에서는 슬라이더·풀러가 맨 앞 (양식이 그렇게 되어 있음)."""
    rank, _ = accessory_rank(name)
    if group == "hardware" and rank in (51, 52):
        rank -= 50          # 슬라이더 1, 풀러 2
    up = str(name or "").upper()
    size = 0.0
    if 50 <= rank <= 53 or rank in (1, 2):      # 지퍼류: 호수 작은 것 먼저
        m = re.search(r"#\s*(\d+)|(\d+)\s*#|(\d+)\s*호", up)
        size = float(next(g for g in m.groups() if g)) if m else 99
    elif rank < 50:           # 장식: 큰 치수 먼저
        m = re.search(r"(\d+(?:\.\d+)?)\s*(?:MM|미리)|(\d+(?:\.\d+)?)\s*\*\s*(\d+(?:\.\d+)?)|(?<![\d#])(\d{1,3})(?![\d#])", up)
        if m:
            nums = [float(g) for g in m.groups() if g]
            size = -max(nums)
    return (rank, size, index)
