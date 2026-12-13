"""Claude 도우미 (선택 기능).

키가 없으면 이 기능만 꺼지고 나머지는 규칙대로 동작한다.
인증: 'ant auth login' (권장) 또는 환경변수 ANTHROPIC_API_KEY.

1) 단가 고르기: 규칙으로 못 찾은 부자재에 대해, 단가표 후보 중 같은 자재를 고르게 함
2) 검토: 완성된 원가서 요약을 보고 이상한 점(단위·수량·단가 튐 등)을 짚게 함
"""
from __future__ import annotations

import json

MODEL = "claude-opus-5-5"


def _key_file() -> str:
    """사용자 PC에만 저장되는 API 키 파일 (프로그램 폴더 밖이라 zip·GitHub 에 섞이지 않음)."""
    import os
    base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    return os.path.join(base, "CostSheet", "api_key.txt")


def saved_key() -> str:
    import os
    try:
        with open(_key_file(), encoding="utf-8") as f:
            return f.read().strip()
    except OSError:
        return ""


def save_key(key: str) -> None:
    import os
    path = _key_file()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        f.write(key.strip())
    try:
        os.chmod(path, 0o600)
    except OSError:
        pass


def delete_key() -> None:
    import os
    try:
        os.remove(_key_file())
    except OSError:
        pass


def available() -> tuple[bool, str]:
    try:
        import anthropic
    except ImportError:
        return False, "anthropic 패키지가 설치되지 않았습니다."
    import os
    if os.environ.get("ANTHROPIC_API_KEY") or os.environ.get("ANTHROPIC_AUTH_TOKEN") or saved_key():
        return True, ""
    dirs = [os.environ.get("ANTHROPIC_CONFIG_DIR", ""),
            os.path.join(os.path.expanduser("~"), ".config", "anthropic"),
            os.path.join(os.environ.get("APPDATA", ""), "Anthropic") if os.environ.get("APPDATA") else ""]
    if any(d and os.path.isdir(os.path.join(d, "credentials")) for d in dirs):
        return True, ""
    return False, "Claude API 키가 없습니다. 아래 칸에 키를 넣고 저장하세요."


def _call(system: str, user: str, schema: dict, effort: str = "medium") -> dict:
    import anthropic

    import os
    key = saved_key() if not (os.environ.get("ANTHROPIC_API_KEY") or os.environ.get("ANTHROPIC_AUTH_TOKEN")) else ""
    client = anthropic.Anthropic(api_key=key) if key else anthropic.Anthropic()
    resp = client.beta.messages.create(
        model=MODEL,
        max_tokens=16000,
        betas=["server-side-fallback-2026-07-01"],
        fallbacks="default",
        output_config={"effort": effort, "format": {"type": "json_schema", "schema": schema}},
        system=system,
        messages=[{"role": "user", "content": user}],
    )
    if resp.stop_reason == "refusal":
        raise RuntimeError("Claude가 이 요청을 처리하지 않았습니다.")
    if resp.stop_reason == "max_tokens":
        raise RuntimeError("응답이 너무 길어 중간에 끊겼습니다.")
    text = "".join(b.text for b in resp.content if getattr(b, "type", "") == "text")
    return json.loads(text)


def call_safely(fn, *args, **kwargs):
    """UI 용: (결과, 오류메시지)."""
    import anthropic

    try:
        return fn(*args, **kwargs), ""
    except anthropic.AuthenticationError:
        return None, "Claude 인증 실패: API 키 또는 로그인 상태를 확인하세요."
    except anthropic.RateLimitError:
        return None, "Claude 사용량 한도에 걸렸습니다. 잠시 뒤 다시 시도하세요."
    except anthropic.APIConnectionError:
        return None, "Claude 서버에 연결하지 못했습니다 (인터넷 확인)."
    except anthropic.APIStatusError as e:
        return None, f"Claude 오류 ({e.status_code}): {e.message}"
    except (RuntimeError, json.JSONDecodeError) as e:
        return None, f"Claude 응답 처리 실패: {e}"


# ---------------------------------------------------------------------------
PICK_SYSTEM = """당신은 가방 제조사(성원이노베이션)의 원가 담당자를 돕습니다.
중국 공장이 보낸 부자재 이름과, 회사 단가 자료에서 찾은 후보 목록이 주어집니다.
각 부자재마다 '같은 자재'인 후보를 하나 고르세요.
- 크기(mm, #3/#5, 2*10 등), 재질(메탈/나일론/플라스틱), 1WAY/2WAY, 종류(지퍼/슬라이더/도메/가시메/오링/개고리/버클)가 모두 맞아야 같은 자재입니다.
- 비슷하기만 하고 확신이 없으면 고르지 말고 null 로 두세요. 억지로 맞추지 마세요.
- 중국식 표기(예: 5# = #5, 메탈 = 금속, 오링 = O링, 가시메 = 리벳)를 감안하세요.
- 이유는 한국어로 짧게 쓰세요."""

PICK_SCHEMA = {
    "type": "object",
    "properties": {
        "picks": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "item": {"type": "string"},
                    "candidate_id": {"type": ["integer", "null"]},
                    "reason": {"type": "string"},
                },
                "required": ["item", "candidate_id", "reason"],
                "additionalProperties": False,
            },
        }
    },
    "required": ["picks"],
    "additionalProperties": False,
}


def pick_prices(items: list[dict], candidates: dict[str, list[dict]]) -> list[dict]:
    """items: [{name, unit, color, qty}], candidates: name → [{id, name, price, vendor, source}]
    반환: [{item, candidate (dict 또는 None), reason}]"""
    lines = []
    for it in items:
        lines.append(f"## 부자재: {it['name']} (단위 {it.get('unit','')}, 색상 {it.get('color','')})")
        cands = candidates.get(it["name"], [])
        if not cands:
            lines.append("- 후보 없음")
        for c in cands:
            lines.append(f"- id={c['id']}: {c['name']} / {c['price']:,.0f}원 / 업체 {c.get('vendor','')} / 출처 {c['source']}")
    out = _call(PICK_SYSTEM, "\n".join(lines), PICK_SCHEMA, effort="medium")
    by_id = {c["id"]: c for cs in candidates.values() for c in cs}
    result = []
    for p in out.get("picks", []):
        cid = p.get("candidate_id")
        result.append({"item": p.get("item", ""), "candidate": by_id.get(cid) if cid is not None else None,
                       "reason": p.get("reason", "")})
    return result


# ---------------------------------------------------------------------------
REVIEW_SYSTEM = """당신은 가방 제조사(성원이노베이션)의 원가계산서 검토자입니다.
자동으로 작성된 원가계산서 요약과 작성 기록이 주어집니다. 사람이 엑셀을 열기 전에 꼭 봐야 할 점만 짚으세요.
볼 것:
- 단위가 섞였거나(YD/M/SF) 소요량이 비정상적으로 크거나 작은 자재
- 같은 브랜드 양식의 기존 단가와 크게 다른 추정 단가
- 중국 집계표에는 있는데 원가서에 빠진 자재, 원가서에 남은 이전 제품 자재
- 가죽 NET 대비 LOSS 가 지나친 경우
규칙: 근거 없는 추측은 하지 말고, 확인이 필요한 것은 '확인필요'로 표시하세요. 한국어로 간결하게."""

REVIEW_SCHEMA = {
    "type": "object",
    "properties": {
        "summary": {"type": "string"},
        "issues": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "level": {"type": "string", "enum": ["중요", "확인필요", "참고"]},
                    "item": {"type": "string"},
                    "message": {"type": "string"},
                },
                "required": ["level", "item", "message"],
                "additionalProperties": False,
            },
        },
    },
    "required": ["summary", "issues"],
    "additionalProperties": False,
}


def review(context: str) -> dict:
    return _call(REVIEW_SYSTEM, context, REVIEW_SCHEMA, effort="medium")
