"""Mesin konversi Office ke PDF memakai Microsoft Office (hanya Windows).

Hasilnya sama dengan "Save as PDF" di Office. Diatur lewat variabel OFFICE_ENGINE:
"auto" (bawaan) memakai Microsoft Office bila ada, "libreoffice" mematikannya.
"""
import os
import shutil
import subprocess
import sys
from functools import lru_cache
from pathlib import Path

SCRIPT = Path(__file__).with_name("msoffice_export.ps1")
TIMEOUT = int(os.environ.get("MSOFFICE_TIMEOUT", "120"))
# Format OpenDocument dan CSV tetap dikerjakan LibreOffice.
APPS = {
    ".doc": ("word", "Word"), ".docx": ("word", "Word"), ".rtf": ("word", "Word"),
    ".xls": ("excel", "Excel"), ".xlsx": ("excel", "Excel"),
    ".ppt": ("powerpoint", "PowerPoint"), ".pptx": ("powerpoint", "PowerPoint"),
}


class MsOfficeError(Exception):
    pass


@lru_cache(maxsize=None)
def _installed(program):
    if sys.platform != "win32" or not shutil.which("powershell"):
        return False
    import winreg
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, rf"{program}.Application\CLSID"))
    except OSError:
        return False
    return True


def app_for(suffix):
    """Nama aplikasi Office untuk jenis file ini, atau None bila tidak dipakai."""
    if os.environ.get("OFFICE_ENGINE", "auto").lower() == "libreoffice":
        return None
    app = APPS.get(suffix.lower())
    return app[1] if app and _installed(app[1]) else None


def _kill_started(pid_file):
    """Hentikan hanya proses Office yang dibuat oleh konversi ini."""
    if not pid_file.is_file():
        return
    for line in pid_file.read_text(encoding="ascii", errors="ignore").split():
        if line.isdigit():
            subprocess.run(["taskkill", "/F", "/PID", line], capture_output=True, check=False)


def export_pdf(source: Path, target: Path):
    kind = APPS[source.suffix.lower()][0]
    pid_file = target.with_suffix(".pid")
    command = ["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "RemoteSigned",
               "-File", str(SCRIPT), "-Kind", kind, "-Source", str(source.resolve()),
               "-Target", str(target.resolve()), "-PidFile", str(pid_file.resolve())]
    try:
        done = subprocess.run(command, capture_output=True, timeout=TIMEOUT, check=False,
                              creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except subprocess.TimeoutExpired:
        _kill_started(pid_file)
        raise MsOfficeError("waktu habis") from None
    if done.returncode != 0 or not target.is_file() or target.stat().st_size == 0:
        raise MsOfficeError(done.stderr.decode(errors="replace").strip()[:500] or "tidak ada hasil")
