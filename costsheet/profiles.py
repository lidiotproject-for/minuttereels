"""브랜드별 설정. 구조는 template.py 가 자동으로 읽고, 여기에는 예외만 둔다.

새 브랜드 추가: data/templates/ 에 '<브랜드>.xlsx' 를 넣으면 자동으로 목록에 뜬다.
자동 인식이 틀린 칸만 아래에 적는다.
"""
from __future__ import annotations

BRANDS: dict[str, dict] = {
    "APC GOLF":     {"display": "APC 골프",          "price_brands": ["APC"]},
    "ATHE":         {"display": "아떼 (ATHE)",       "price_brands": ["아떼"]},
    "BELIER":       {"display": "벨리에 (BELIER)",   "price_brands": ["벨리에"]},
    "DAKS MEN":     {"display": "닥스 남성",          "price_brands": ["닥스"]},
    "DAKS WOMEN":   {"display": "닥스 여성",          "price_brands": ["닥스여성"]},
    "DEPOUND":      {"display": "드파운드",           "price_brands": []},
    "EASTEND":      {"display": "이스트앤드",         "price_brands": ["이스트앤드"]},
    "EEREP":        {"display": "이렙 (EEREP)",      "price_brands": [],
                     "header": {"style": "E9", "season": "E8"}},
    "HAZZYS":       {"display": "헤지스 (HAZZYS)",   "price_brands": []},
    "HOMESHOPPING": {"display": "홈쇼핑",            "price_brands": []},
    "INSILENCE":    {"display": "인사일런스",         "price_brands": ["인사일런스"]},
    "JILL":         {"display": "질스튜어트 (JILL)", "price_brands": ["질 스튜어트"]},
    "OFFWHITE":     {"display": "오프화이트",         "price_brands": ["오프화이트"],
                     "header": {"style": "E9", "season": "E8"}},
    "PLATFORM":     {"display": "플랫폼",            "price_brands": []},
    "TRIMARCH":     {"display": "트리마치",           "price_brands": ["트리마치"]},
    "VUNQUE":       {"display": "분크 (VUNQUE)",     "price_brands": ["분크"],
                     "header": {"style": "E9", "season": "E8"}},
}


def get(brand: str) -> dict:
    return BRANDS.get(brand, {"display": brand, "price_brands": []})
