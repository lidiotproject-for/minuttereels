---
description: 테스트 → VERSION 올리기 → 커밋·push (설치된 PC 자동 업데이트)
---
1. `python -m pytest tests -q` 실행. 실패하면 멈추고 이유를 쉬운 말로 알려줘.
2. `git status` 로 바뀐 파일 확인. data/, output/, *.xlsx, *.pdf, *.zip, 업체명이 들어간 파일이 올라가지 않는지 확인.
3. VERSION 끝자리를 하나 올리고 (큰 변경이면 가운데 자리), CLAUDE.md 상태 칸 날짜·버전도 맞춰.
4. 한국어 커밋 메시지로 커밋하고 개발 브랜치 claude/brand-cost-sheet-automation-vf4car 에 push.
5. "다음에 작지생성 아이콘을 켜면 자동 업데이트됩니다" 라고 알려줘.
$ARGUMENTS
