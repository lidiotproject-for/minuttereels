"""LibreOffice 로 다시 계산해 '계산값'까지 저장 (미리보기·카톡 보기에서 빈칸 방지).

LibreOffice 가 없으면 원본 그대로 두고, 엑셀이 열 때 다시 계산하도록 표시만 해 둔다.
"""
from __future__ import annotations

import glob
import os
import shutil
import subprocess
import tempfile

WINDOWS_PATHS = [
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
]


def find_soffice() -> str | None:
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in WINDOWS_PATHS + glob.glob("/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if os.path.exists(p):
            return p
    return None


def _profile_dir() -> str:
    """LibreOffice 설정 폴더를 매번 새로 만들지 않고 재사용 (윈도우에서 매번 만들면 느림)."""
    base = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), ".cache")
    return os.path.join(base, "CostSheet", "lo_profile")


def _convert(exe: str, src: str, outdir: str, profile_path: str, timeout: int) -> str | None:
    profile = "file:///" + profile_path.replace("\\", "/").lstrip("/")
    cmd = [exe, f"-env:UserInstallation={profile}", "--headless", "--calc",
           "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", outdir, src]
    subprocess.run(cmd, capture_output=True, timeout=timeout, check=False)
    out = os.path.join(outdir, os.path.basename(src))
    return out if os.path.exists(out) else None


def recalc_xlsx(data: bytes, timeout: int = 120) -> tuple[bytes, str]:
    """(결과 bytes, 메시지). 실패하면 원본 bytes 를 돌려준다."""
    exe = find_soffice()
    if not exe:
        return data, "LibreOffice 없음: 엑셀에서 열면 자동 계산됩니다."
    with tempfile.TemporaryDirectory() as d:
        src = os.path.join(d, "in.xlsx")
        outdir = os.path.join(d, "out")
        os.makedirs(outdir)
        with open(src, "wb") as f:
            f.write(data)
        out = None
        try:
            try:
                os.makedirs(_profile_dir(), exist_ok=True)
                out = _convert(exe, src, outdir, _profile_dir(), timeout)
            except OSError:
                out = None
            if out is None:  # 재사용 설정이 잠겨 있거나 깨졌으면 새 설정으로 한 번 더
                out = _convert(exe, src, outdir, os.path.join(d, "profile"), timeout)
        except (subprocess.TimeoutExpired, OSError) as e:
            return data, f"다시 계산 실패 ({e.__class__.__name__}): 원본으로 저장"
        if not out:
            return data, "다시 계산 실패: 원본으로 저장"
        with open(out, "rb") as f:
            return f.read(), "LibreOffice 로 계산값까지 저장했습니다."
