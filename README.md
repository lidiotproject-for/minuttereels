# 원가계산서 자동 작성

중국 공장에서 오는 **소요량 파일(单用量表格 / 자재집계표)** 을 올리고 **브랜드·품번**을 고르면,
그 브랜드 양식에 맞춘 **원가계산서 엑셀(.xlsx)** 을 만들어 저장하는 웹 프로그램입니다.
(Streamlit 웹 화면 — 내 PC에서 띄워 브라우저로 쓰거나, 사내 서버에 띄워 여럿이 함께 씁니다.)

## 하는 일

1. 소요량 파일 읽기 — 요척 블록(가죽·안감·원단·보강재)과 부자재 표를 찾아 화면에 보여 줌 (종류·수량 수정 가능)
2. 브랜드 양식 분석 — 원가서 표, 요척 시트, 시트 간 연결(링크)을 자동으로 찾아 맞춤
3. 채우기
   - 요척 시트에 부위별 가로·세로·수량 입력 → 원가서는 양식의 기존 수식이 그대로 계산
   - 보강재: 기준표(나누는 값 교체 + 가로·세로 1.5cm 여유)로 NET 계산, 양식에 없는 보강재는 행 추가
   - 부자재: 지퍼/장식/웨빙 칸에 배치, 칸이 모자라면 행 추가 (합계 범위 자동 확장)
   - 단가: 같은 브랜드 양식 → 다른 양식 → 원부자재단가표 순서로 찾음. 못 찾으면 **공란**
4. 표시 — 고친 칸 하늘색, 추정 단가 주황색, 확인필요 노란색(+메모). `자동작성_확인` 시트에 전체 목록
5. LibreOffice 가 있으면 계산값까지 저장 (미리보기에서 빈칸으로 안 보이게)

원칙: **모르는 건 공란으로 둔다. 억지로 맞추지 않는다.** 원본 양식은 절대 수정하지 않고 새 파일로 저장합니다.

## AI 도우미 (선택)

- **AI로 못 찾은 단가 고르기**: 규칙으로 못 찾은 부자재 단가를 Claude 가 후보 중에서 고르고 근거를 표시 (주황색 '추정'으로만 들어감)
- **AI 검토 받기**: 완성된 원가서를 보고 이상한 점(단위, 빠진 자재 등)을 짚어 줌

Claude API 키가 있어야 동작합니다 (없어도 나머지 기능은 모두 동작):

1. https://platform.claude.com 가입·로그인 → Billing 에서 크레딧 충전 → API Keys 에서 키 만들기 (`sk-ant-...`)
2. 프로그램 왼쪽 **AI 도우미** 칸에 키를 붙여 넣고 **키 저장** — 이 PC에만 저장됩니다 (`%APPDATA%\CostSheet\api_key.txt`, 프로그램 폴더 밖)

환경변수 `ANTHROPIC_API_KEY` 나 `ant auth login` 으로 설정해도 됩니다.

## 설치·실행 (윈도우)

1. Python 3.13 설치 — 터미널에서 `winget install -e --id Python.Python.3.13` (또는 python.org 에서 받아 "Add python.exe to PATH" 체크)
2. (권장) [LibreOffice](https://www.libreoffice.org/) 설치 — 계산값 저장용
3. 이 폴더에 `data` 폴더를 아래처럼 만들기
4. `실행.bat` 더블클릭 → 처음엔 필요한 패키지를 설치하고, 브라우저가 열립니다 (http://localhost:8501)

만든 파일은 `output` 폴더에 저장되고, 화면의 **엑셀 받기** 버튼으로도 받을 수 있습니다.

## data 폴더 (회사 자료 — 저장소에 올리지 않음)

이 저장소는 **공개** 저장소라서 원가·단가·거래처가 들어 있는 엑셀은 올리지 않습니다 (`.gitignore` 로 제외).
각 PC에서 직접 넣어 주세요.

```
data/
  templates/          브랜드별 원가계산서 양식 (파일 이름 = 브랜드 이름)
    HAZZYS.xlsx
    JILL.xlsx
    ...
  원부자재단가표.xlsx   ERP 구매현황내역 (단가 찾기용, 없어도 동작)
  samples/            (선택) 테스트용 소요량 파일
```

### 브랜드 추가

`data/templates/` 에 `새브랜드.xlsx` 양식을 넣으면 자동으로 목록에 나옵니다.
단가표의 브랜드 이름이 다르면 `costsheet/profiles.py` 의 `BRANDS` 에 한 줄 추가하세요.

## 개발자용

```
pip install -r requirements.txt
streamlit run app.py
python -m pytest tests      # data/ 가 있을 때 16개 브랜드 생성 테스트
```

| 파일 | 내용 |
|---|---|
| `costsheet/china.py` | 중국 소요량 파일 읽기 |
| `costsheet/template.py` | 브랜드 양식 구조 분석 |
| `costsheet/generator.py` | 원가계산서 작성 |
| `costsheet/rules.py` | 보강재 기준표·자재 이름 규칙 |
| `costsheet/prices.py` | 단가 찾기 |
| `costsheet/ai.py` | Claude 단가 고르기·검토 |
| `costsheet/recalc.py` | LibreOffice 재계산 |
| `costsheet/xlrows.py` | 행 삽입(수식·병합·이미지 이동) |
