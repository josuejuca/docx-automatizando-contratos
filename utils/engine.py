# utils/engine.py
# Detecta o sistema operacional e qual suíte de escritório usar para gerar PDF.
#   linux   -> libreoffice
#   windows -> microsoft-office (Word/PowerPoint via COM), com fallback p/ libreoffice
# Override manual: variável de ambiente OFFICE_ENGINE=libreoffice|microsoft-office
import os
import platform
import shutil
from functools import lru_cache
from pathlib import Path
from typing import Optional

SOURCE_LIBREOFFICE = "libreoffice"
SOURCE_MS_OFFICE = "microsoft-office"

_WIN_LO_PATHS = [
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
]


def detect_os() -> str:
    """Retorna 'windows', 'linux' ou 'macos'."""
    name = platform.system().lower()
    if name.startswith("win"):
        return "windows"
    if name == "darwin":
        return "macos"
    return "linux"


def find_libreoffice() -> Optional[str]:
    """Caminho do executável do LibreOffice ou None."""
    cmd = shutil.which("libreoffice") or shutil.which("soffice") or shutil.which("loffice")
    if cmd:
        return cmd
    if detect_os() == "windows":
        for p in _WIN_LO_PATHS:
            if Path(p).exists():
                return p
    return None


def has_ms_office() -> bool:
    """True se for Windows, com pywin32 e Word registrado no COM."""
    if detect_os() != "windows":
        return False
    try:
        import win32com.client  # noqa: F401
        import pythoncom  # noqa: F401
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application"))
        return True
    except Exception:
        return False


@lru_cache(maxsize=None)
def detect_engine(prefer: Optional[str] = None) -> str:
    """
    Escolhe o motor de conversão. Ordem de preferência:
      1) OFFICE_ENGINE (env)   2) `prefer`   3) padrão do SO
    Se o preferido não estiver disponível, cai automaticamente no outro.
    Levanta RuntimeError se nenhum estiver instalado.
    """
    available = {
        SOURCE_LIBREOFFICE: find_libreoffice() is not None,
        SOURCE_MS_OFFICE: has_ms_office(),
    }
    default = SOURCE_MS_OFFICE if detect_os() == "windows" else SOURCE_LIBREOFFICE
    wanted = os.environ.get("OFFICE_ENGINE") or prefer or default
    if wanted not in available:
        wanted = default
    order = [wanted] + [s for s in available if s != wanted]
    for source in order:
        if available[source]:
            return source
    raise RuntimeError(
        "Nenhum motor de conversão encontrado (instale LibreOffice ou Microsoft Office)."
    )


def engine_info(prefer: Optional[str] = None) -> dict:
    try:
        source = detect_engine(prefer)
    except RuntimeError:
        source = None
    return {"os": detect_os(), "source": source}
