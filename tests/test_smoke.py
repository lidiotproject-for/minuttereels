"""data/ 폴더에 양식과 샘플이 있을 때 모든 브랜드가 만들어지는지 확인한다.

    python -m pytest tests
"""
from pathlib import Path

import pytest

from costsheet import china, generator

ROOT = Path(__file__).resolve().parents[1]
TEMPLATES = ROOT / "data" / "templates"
SAMPLE = ROOT / "data" / "samples" / "중국전달소요량.xlsx"

pytestmark = pytest.mark.skipif(
    not (TEMPLATES.exists() and SAMPLE.exists()),
    reason="data/ 폴더에 양식·샘플이 없음 (공개 저장소에는 올리지 않음)",
)


def test_china_parse():
    cs = china.parse(SAMPLE.read_bytes(), SAMPLE.name)
    assert cs.blocks and cs.accessories


@pytest.mark.parametrize("brand", generator.list_brands(str(TEMPLATES)) if TEMPLATES.exists() else [])
def test_generate(brand):
    cs = china.parse(SAMPLE.read_bytes(), SAMPLE.name)
    res = generator.generate(
        cs, str(TEMPLATES), brand,
        generator.Inputs(style_no="TEST-001"),
        opts=generator.Options(),
    )
    assert res.xlsx[:2] == b"PK"
    assert "TEST-001" in res.filename
