"""다른 PC에 깔 배포용 zip 만들기 (회사 자료 포함 — 외부 공유 금지).

    python scripts/make_package.py

- 프로그램 파일: git 에 올라간 파일 전부
- data/ (양식·단가표·샘플·학습자료) 전부
- data/문서/*.pdf 는 zip 맨 위로 꺼내 둠 (설치가이드 등)
- .venv, output, 키 파일은 넣지 않음
결과: output/원가계산서_프로그램_전체(자료포함).zip
  zip 안 모양 (새로 까는 PC 용, 12-30):
    원가계산서_프로그램/
      실행.bat      ← 처음엔 자동 설치 후 실행, 다음부터 바로 실행
      사용법.pdf    ← data/문서/사용법.pdf (있으면)
      프로그램/     ← 나머지 전부 (프로그램·data·output·문서)
  --handoff: .git 까지 넣은 output/원가계산서_개발인수인계.zip (다른 PC 에서 이어서 개발)
"""
import os
import subprocess
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TOP = "원가계산서_프로그램"


INNER = "프로그램"
# 맨 바깥 실행.bat: 안쪽 폴더 이름을 bat 안에 한글로 쓰지 않음 (코드페이지 문제 방지) — scripts\run.ps1 이 있는 폴더를 찾음
LAUNCHER = (
    "@echo off\r\n"
    "cd /d \"%~dp0\"\r\n"
    "set \"APPDIR=\"\r\n"
    "for /d %%D in (*) do if exist \"%%D\\scripts\\run.ps1\" set \"APPDIR=%%D\"\r\n"
    "if not defined APPDIR (\r\n"
    "  echo Program folder not found. Please unzip the whole folder again.\r\n"
    "  pause\r\n"
    "  exit /b 1\r\n"
    ")\r\n"
    "powershell -NoProfile -ExecutionPolicy Bypass -File \"%~dp0%APPDIR%\\scripts\\run.ps1\"\r\n"
    "pause\r\n"
)


def git_files() -> list[str]:
    return [f for f in subprocess.check_output(["git", "-c", "core.quotepath=off", "ls-files", "-z"]).decode().split("\0") if f]


def main() -> str:
    """새로 까는 PC 용: 맨 바깥에는 실행.bat · 사용법.pdf 만, 나머지는 프로그램/ 폴더 안."""
    os.chdir(ROOT)
    os.makedirs("output", exist_ok=True)
    out = os.path.join("output", f"{TOP}_전체(자료포함).zip")
    inner = f"{TOP}/{INNER}"
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(f"{TOP}/실행.bat", LAUNCHER)
        prompt = os.path.join("scripts", "claude_install_prompt.md")
        if os.path.exists(prompt):
            # 사용자가 설치를 못 하면 이 파일과 zip 을 Claude 에게 주고 설치를 맡김
            z.writestr(f"{TOP}/Claude에게_설치_맡기기.txt", open(prompt, encoding="utf-8").read().replace("\n", "\r\n").encode("utf-8-sig"))
        guide = os.path.join("data", "문서", "사용법.pdf")
        if os.path.exists(guide):
            z.write(guide, f"{TOP}/사용법.pdf")
        for f in git_files():
            z.write(f, f"{inner}/{f}")
        for base, _, names in os.walk("data"):
            for n in names:
                if n.startswith("~$"):
                    continue
                p = os.path.join(base, n)
                if os.path.dirname(p) == os.path.join("data", "문서"):
                    if n != "사용법.pdf":
                        z.write(p, f"{inner}/문서/{n}")
                else:
                    z.write(p, f"{inner}/{p.replace(os.sep, '/')}")
        z.writestr(f"{inner}/output/", "")
    return out


def flat() -> str:
    """예전 모양 (모든 파일이 맨 위) — 개발 인수인계용."""
    os.chdir(ROOT)
    files = git_files()
    os.makedirs("output", exist_ok=True)
    out = os.path.join("output", f"{TOP}_flat.zip")
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for f in files:
            z.write(f, f"{TOP}/{f}")
        for base, _, names in os.walk("data"):
            for n in names:
                if n.startswith("~$"):
                    continue
                p = os.path.join(base, n)
                if os.path.dirname(p) == os.path.join("data", "문서"):
                    z.write(p, f"{TOP}/{n}")
                else:
                    z.write(p, f"{TOP}/{p.replace(os.sep, '/')}")
        z.writestr(f"{TOP}/output/", "")
    return out


def handoff() -> str:
    """다른 PC에서 Claude 로 이어서 수정할 수 있는 인수인계 zip (.git 포함, 회사 자료 포함)."""
    os.chdir(ROOT)
    out = os.path.join("output", "원가계산서_개발인수인계.zip")
    tmp = flat()
    with zipfile.ZipFile(tmp) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for i in src.infolist():
            z.writestr(i, src.read(i.filename))
        for base, _, names in os.walk(".git"):
            if os.path.normpath(base).split(os.sep)[:2] == [".git", "logs"]:
                continue
            for n in names:
                p = os.path.join(base, n)
                z.write(p, f"{TOP}/{p.replace(os.sep, '/')}")
    os.remove(tmp)
    return out


if __name__ == "__main__":
    import sys
    print(handoff() if "--handoff" in sys.argv else main())
