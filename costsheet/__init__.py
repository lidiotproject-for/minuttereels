"""성원이노베이션 원가계산서 자동 작성 엔진.

중국 공장 자재집계표(单用量表格) → 브랜드별 원가계산서 양식 자동 채움.
"""

__version__ = "0.1.0"

import os as _os


def read_version() -> str:
    """프로그램 폴더의 VERSION 파일 (없으면 빈 문자열)."""
    try:
        p = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), "VERSION")
        with open(p, encoding="utf-8") as f:
            return f.read().strip()
    except OSError:
        return ""


# 프로그램이 켜질 때 읽힌 버전. 실행 중에 파일을 덮어쓰면 화면(app.py)과 달라진다.
LOADED_VERSION = read_version()
