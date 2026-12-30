# Claude 에게: 이 PC 에 원가계산서 프로그램 설치를 끝까지 맡깁니다

이 파일을 받은 Claude 는 **이 윈도우 PC 에 프로그램 설치를 끝내고, 화면이 열리는 것까지 확인**해 주세요.
사용자는 개발자가 아닙니다. 사용자에게는 쉬운 한국어로, 지금 무엇을 하는지만 짧게 알려 주세요.
명령은 직접 실행하고, 오류가 나면 원인을 찾아 고친 뒤 다시 진행하세요. 사용자에게 명령을 치게 하지 마세요.

## 무엇인가
- 가방 원가계산서를 자동으로 만드는 프로그램 (Python + Streamlit, 화면은 크롬 http://localhost:8501).
- zip 안 모양: `원가계산서_프로그램\실행.bat`, `사용법.pdf`, `프로그램\` (app.py, costsheet, scripts, data, requirements.txt …)
- `프로그램\data\` 에는 회사 원가·단가·거래처 자료가 있습니다. **수정·삭제·외부 업로드 금지.**

## 설치 순서 (PowerShell)
1. **zip 찾기·풀기**: 다운로드·바탕화면·카카오톡 받은 파일 폴더에서 `원가계산서_설치파일.zip`(또는 `원가계산서_프로그램_전체(자료포함).zip`)을 찾아
   `바탕화면\원가계산서_프로그램` 으로 풉니다 (`Expand-Archive`). 이미 있으면 사용자에게 묻고, 예전 폴더는 `_old_날짜` 로 이름만 바꿔 둡니다.
   - 풀린 뒤 `...\원가계산서_프로그램\프로그램\app.py` 가 있어야 합니다 (한 겹 더 들어가 있으면 그 안쪽 기준).
   - 인터넷에서 받은 파일 차단 해제: `Get-ChildItem -Recurse <폴더> | Unblock-File`
2. **Python 3.11~3.13**: `py -3.13 --version` 또는 `python --version` 확인. 없으면
   `winget install -e --id Python.Python.3.13 --scope user --silent --accept-package-agreements --accept-source-agreements`
   (winget 이 없으면 python.org 설치 파일을 받아 "Add python.exe to PATH" 체크하고 설치). 설치 뒤 새 PowerShell 에서 다시 확인.
3. **부품 설치** (`프로그램` 폴더에서):
   ```
   py -3.13 -m venv .venv          # py 가 없으면 python -m venv .venv
   .venv\Scripts\python -m pip install --upgrade pip
   .venv\Scripts\python -m pip install -r requirements.txt pytest
   (Get-FileHash requirements.txt -Algorithm SHA256).Hash | Set-Content .venv\requirements.sha256 -Encoding ASCII
   ```
4. **LibreOffice** (계산값 저장용, 권장): `C:\Program Files\LibreOffice\program\soffice.exe` 가 없으면
   `winget install -e --id TheDocumentFoundation.LibreOffice --silent --accept-package-agreements --accept-source-agreements`. 실패해도 계속 진행 (없어도 동작).
5. **바탕화면 아이콘**: `powershell -NoProfile -ExecutionPolicy Bypass -File scripts\shortcut.ps1` → 바탕화면에 '작지생성'.
6. **점검**: `.venv\Scripts\python -m pytest tests -q -p no:cacheprovider` → `17 passed` 가 나와야 합니다
   (LibreOffice 가 없으면 일부가 skip 될 수 있음, failed 가 0 이면 OK).
7. **실행 확인**: `원가계산서_프로그램\실행.bat` 을 실행 (또는 `.venv\Scripts\python -m streamlit run app.py`).
   크롬에서 http://localhost:8501 이 열리고 "① 소요량 파일" 화면이 보이면 성공. 왼쪽 위 프로그램 버전도 확인.
   처음 실행 때 자동 업데이트로 최신 버전을 GitHub 에서 받습니다 (정상).
8. **마무리 보고**: 사용자에게 아래처럼 알려 주세요.
   - 설치 완료, 버전 v○○
   - 다음부터는 바탕화면 **'작지생성'** 아이콘만 누르면 됨 / 완성 파일은 바탕화면 **'원가계산서 결과'** 폴더
   - 끝낼 때는 검은 창을 닫으면 됨

## 자주 나는 문제
- `실행 정책` 오류 → `-ExecutionPolicy Bypass` 로 실행, 또는 `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned`.
- `python` 이 Microsoft Store 를 엶 → 설정 > 앱 > 앱 실행 별칭에서 python 끄고 winget 으로 설치.
- pip 설치 실패 → 인터넷·회사 방화벽 확인, `--trusted-host pypi.org --trusted-host files.pythonhosted.org` 로 재시도.
- 한글 경로 문제 → 설치 폴더를 `C:\원가계산서` 같은 짧은 경로로 옮겨 다시 진행.
- 8501 포트 사용 중 → 이전 검은 창(streamlit)을 닫고 다시 실행.
- 화면은 뜨는데 "브랜드 양식 없음" → `프로그램\data\templates\` 에 xlsx 16개가 있는지 확인 (zip 을 통째로 다시 풀기).

## 하지 말 것
- `data\` 안 파일 수정·삭제, 회사 파일을 인터넷·다른 서비스에 올리기
- 프로그램 코드 수정 (설치만 합니다. 코드 문제로 보이면 오류 내용을 사용자에게 보여 주고 개발 담당에게 전달하라고 안내)
