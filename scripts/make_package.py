"""다른 PC에 깔 배포용 zip 만들기 (회사 자료 포함 — 외부 공유 금지).

    python scripts/make_package.py

- 프로그램 파일: git 에 올라간 파일 전부
- data/ (양식·단가표·샘플·학습자료) 전부
- data/문서/*.pdf 는 zip 맨 위로 꺼내 둠 (설치가이드 등)
- .venv, output, 키 파일은 넣지 않음
결과: output/원가계산서_프로그램_전체(자료포함).zip
  --handoff: .git 까지 넣은 output/원가계산서_개발인수인계.zip (다른 PC 에서 이어서 개발)
"""
import os
import subprocess
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TOP = "원가계산서_프로그램"


def main() -> str:
    os.chdir(ROOT)
    files = [f for f in subprocess.check_output(["git", "ls-files", "-z"]).decode().split("\0") if f]
    os.makedirs("output", exist_ok=True)
    out = os.path.join("output", f"{TOP}_전체(자료포함).zip")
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
    tmp = main()
    with zipfile.ZipFile(tmp) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for i in src.infolist():
            z.writestr(i, src.read(i.filename))
        for base, _, names in os.walk(".git"):
            if os.path.normpath(base).split(os.sep)[:2] == [".git", "logs"]:
                continue
            for n in names:
                p = os.path.join(base, n)
                z.write(p, f"{TOP}/{p.replace(os.sep, '/')}")
    return out


if __name__ == "__main__":
    import sys
    print(handoff() if "--handoff" in sys.argv else main())
