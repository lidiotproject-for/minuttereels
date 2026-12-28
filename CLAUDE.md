# 원가계산서 자동 작성 프로그램 — Claude 인수인계

가방 제조사의 원가 업무 자동화. 중국 공장의 소요량 파일(单用量表格 / 자재집계표)을 올리고
브랜드·품번을 고르면, 그 브랜드 원가계산서 양식에 맞춰 엑셀(.xlsx)을 완성한다.
Streamlit 웹 화면(한국어), 윈도우 PC에서 `설치.bat` → `실행.bat` 으로 사용.

## 꼭 지킬 원칙 (사용자 요구)
1. **모르는 건 공란으로 둔다. 억지로 맞추지 않는다.** 대신 노란색 + 메모로 "확인필요".
2. 원본 양식은 절대 수정하지 않는다. 항상 새 파일로 저장. 덮어쓰기 전에 묻는다.
3. 고친 칸 색 표시: 하늘색 DDEBF7(채움) · 주황 FCE4D6(추정 단가) · 노랑 FFFF00(확인필요).
4. 결과는 xlsx 만. LibreOffice 로 재계산해 계산값까지 저장(미리보기 빈칸 방지).
5. 사용자는 한국어로 소통. 비개발자이므로 설명은 쉬운 말로, 화면 단계 위주로.

## 회사 자료는 이 저장소에 없다 (공개 저장소)
- `data/` 는 .gitignore — 브랜드 양식 16개(`data/templates/*.xlsx`), `data/원부자재단가표.xlsx`,
  `data/samples/중국전달소요량.xlsx`, `data/학습자료/*.md`, `data/문서/*.pdf`.
- 원가·단가·거래처가 들어 있으므로 **절대 커밋하지 말 것**. `*.xlsx`, `output/` 도 제외.
- 자료는 사용자의 배포용 zip(`원가계산서_프로그램_전체(자료포함).zip`)과 Google Drive
  폴더 "원가계산서 자동작성 프로그램"에 있다. 없으면 사용자에게 받아서 `data/` 에 넣는다.
- 전체 개발 대화 기록과 상세 학습정리(브랜드별 양식 구조, 시행착오)도 그 Drive 폴더에 있다
  ("개발 대화 기록", "원가계산서_프로그램_학습정리").

## 구조
| 파일 | 역할 |
|---|---|
| `app.py` | Streamlit 화면: ① 소요량 업로드 ② 브랜드·품번 ③ 단가 확인(+AI) ④ 생성·다운로드(+AI 검토) |
| `costsheet/china.py` | 소요량 파일 파서. B열 `규 격` = 요척 블록 머리, H 나누는 값, I LOSS, J 단위. 부자재 표 A `품명` |
| `costsheet/template.py` | 양식 분석: 원가서 표(품목+단가 머리글), 요척 블록, 시트 간 링크로 블록↔원가서 행 매칭 |
| `costsheet/generator.py` | 원가서 작성 본체 (`generate()`), 단가 미리보기 (`price_preview()`) |
| `costsheet/rules.py` | 보강재 기준표(나누는 값·LOSS), 자재 키, 재질 충돌(메탈↔나일론, 1WAY↔2WAY) |
| `costsheet/prices.py` | 단가 찾기: 같은 브랜드 양식 → 다른 양식 → ERP 단가표. 유사도 0.72 이상 |
| `costsheet/profiles.py` | 브랜드 표시 이름, 단가표 브랜드명, 머리글 위치 예외 |
| `costsheet/photo.py` | 제품 사진: 소요량 파일 그림 추출(맨 위 = 제품 추정), 원가서 머리글 위 가장 오른쪽 그림(=제품 사진, 왼쪽은 로고)을 테두리 틀 안에 비율 유지로 교체 |
| `costsheet/simplify.py` | 부자재 이름 간소화(사용자 형식): `S/L 0.4`(T 없음), `고발포 1T`, `철오링 10*2T`(두께는 뒤+T), `타원왈자비조 38mm`, `웨빙 30mm`. 도금(사틴·가랑까지 적힌 그대로)은 원가서 **비고** 칸. 업체명 등 빼는 말은 `data/간소화_빼는말.txt`(회사 자료, 커밋 금지). 못 줄이면 원래 이름 그대로 |
| `costsheet/xlrows.py` | 행 삽입(수식·병합·높이·이미지·조건부서식 이동) |
| `costsheet/recalc.py` | LibreOffice headless 재계산 |
| `costsheet/ai.py` | Claude API: 단가 고르기·검토. 모델 `claude-opus-5-5`, structured output, 서버측 fallback. 키는 `%APPDATA%\CostSheet\api_key.txt` 또는 `ANTHROPIC_API_KEY` |
| `scripts/install.ps1` | 설치.bat 이 실행: Python 3.13(winget)·LibreOffice(선택)·.venv·바탕화면 바로가기 |
| `scripts/run.ps1` · `update.ps1` | 실행.bat(고정, 바꾸지 말 것) → run.ps1: 자동 업데이트 → 부품 확인 → streamlit. update.ps1 은 GitHub 개발 브랜치의 `VERSION` 이 더 높을 때만 zip 받아 교체(`_backup` 보관, data·output·.venv 제외) |
| `VERSION` | **배포 스위치.** 이 숫자를 올려 push 하면 설치된 PC 가 다음 실행 때 업데이트됨. 테스트 통과 후에만 올릴 것 |
| `scripts/make_china_form.py` | 공장 전달용 자재집계표 양식 생성 (빈 양식 / `--example` 예시) |
| `scripts/make_order_doc.py` | 부자재·장식 넣는 순서 정리표 (rules.ACC_ORDER 그대로) → output/부자재_장식_순서규칙.xlsx |
| `scripts/overwrite_update.ps1` | 다른 PC 덮어쓰기 묶음의 apply.ps1 원본: 폴더 찾기→백업→git/zip 최신→data 넣기(업체 목록은 줄 합치기, 양식·단가표는 없을 때만)→부품→pytest→완료 |
| `scripts/make_package.py` | 배포 zip 생성 (data 포함, 로컬 전용). `--handoff` = .git 포함 개발 인수인계 zip (`이어서_작업하기.md` 참고) |

## 실행·테스트
```
pip install -r requirements.txt
streamlit run app.py
python -m pytest tests          # data/ 가 있을 때 16개 브랜드 생성 테스트 (없으면 skip)
python scripts/make_package.py  # 배포 zip → output/
```

## 핵심 규칙 요약
- 보강재 NET = Σ((가로+1.5)×(세로+1.5)×수량) ÷ 기준 나누는 값 (원단·안감 여유 +1).
  나누는 값: 420D 9290, 210D 12540, 옥스포드 12540, 마이크로 11148, B/T 10200, 토이론 9140, 토프론 9290,
  EVA 9290, 고발포 9290, 고밀도부직포 9290, L/B 8820, 퀼트 9754, 투명필름 5000, VXP 8590, S/L 12077,
  부직포 8825, K520/K530 8360, 200자보루 11618(LOSS 0.2). 표에 없는 보강재는 공장 값 + 확인필요.
- 보강재는 종류·규격이 **정확히 같은** 원가서 행에만 넣고, 없으면 새 행 추가.
- 가죽은 SF 행 → 빈 원자재 행 → YD 아닌 행 순서. YD 원단 행에 넣지 않는다.
- 부자재는 지퍼/장식/웨빙 묶음 **안쪽**에 행을 추가(병합 라벨·SUM 범위 확장).
- 부자재 순서(`rules.ACC_ORDER`): 장식 → 지퍼 → 슬라이더 → 풀러 → 치절·도메 → 웨빙류. 구분 칸 있는 양식의 장식 칸은 슬라이더·풀러가 맨 위.
  흩어진 부자재 칸은 장식·지퍼가 가장 많은 한 덩어리만 사용(보강재 아래 빈 줄 금지).
- 중국/한국: 화면 ③ 표 '구분' > 소요량 파일 '구분'·'생산처'(요척 블록 = 오른쪽 소계표 아래 H열 2줄, 부자재 표 = F:G 구분 · H:J 생산처) > 자동(같은 브랜드 양식에서 한국 업체로 쓰던 자재면 한국).
  중국 업체 목록 `data/중국업체.txt`(커밋 금지, 화면 왼쪽에서 편집). 공장 전달용 새 자재집계표 양식: `python scripts/make_china_form.py --example` → output/자재집계표_양식.xlsx·예시.xlsx (한·중 표기, 노란 칸만 입력, 예전 파일과 같은 위치로 읽힘).
- 업체명은 같은 브랜드 양식에서 찾은 경우만, 아니면 "중국". 구분은 중국/한국/본사공급.
- LF 계열(ATHE·DAKS·HAZZYS·JILL)은 '자재수급여부' 칸(template cols['supply'])에 구분을 씀.
- 자재집계표 ⑤ 소모·포장 표 → 원가서 소모품 행에 묶음(generator.CONSUMABLE_GROUPS)으로 맞춰 소요량·사양·업체 기입.
  못 맞추면 확인필요 기록(행 추가 안 함). 기본정보(브랜드·컬러·사이즈·샘플#·시즌)는 화면 ② 에 자동 채움.
- 시트 참조는 `'원단.안감'!G23` 처럼 따옴표 (LibreOffice #NAME? 방지).
- 공임·마진·임가공비는 양식 값 그대로.
- 양식의 이전 제품 사진은 항상 지운다. 넣을 사진이 없으면 확인필요로 기록.

## 상태 (2026-12-28, VERSION 1.4.2)
- 16개 브랜드 생성·재계산 검증 완료, 웹 화면 E2E 확인. AI 기능은 실제 키로 미검증.
- 설치·자동 업데이트·작지생성 아이콘·크롬 열기·바탕화면 저장은 윈도우 실기 미검증 (pwsh 문법·흐름만 확인).
  사용자 PC 에서 설치는 되어 사용 중 (사진 단계 오류 → 재실행 안내로 해결).
- 한 장 요약(먼저 읽기): `data/학습자료/최신_규칙_요약.md`. 터미널 명령 `.claude/commands/` — /resume /check /deploy.
- 상세 경과·시행착오: `data/학습자료/원가계산서_프로그램_학습정리.md` 10장, 대화 전체: `data/학습자료/개발_대화기록.md`.
- 설치 zip 을 다시 만들 때 한글 파일명(설치.bat·실행.bat)이 빠지지 않게 `git -c core.quotepath=off ls-files -z` 사용, 만든 뒤 목록 확인.
- 다음 할 일: 실제 소요량 파일로 브랜드별 결과 검토 → 규칙 보정, 단가표에 없는 부자재 단가 정리,
  아이콘 그림(사용자가 그림 주면), 다른 형식 소요량 파일(PDF·사진) 읽기(AI).
- 개발 브랜치: `claude/brand-cost-sheet-automation-vf4car` (main 없음). PR 은 요청 시에만.
