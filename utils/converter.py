# utils/converter.py
# Conversão DOCX/PPTX -> PDF com o motor detectado em utils.engine.
# Cada função retorna o `source` realmente usado ("libreoffice" | "microsoft-office"),
# permitindo devolvê-lo no payload. Se o Office falhar, tenta o LibreOffice.
import subprocess
from pathlib import Path
from typing import Optional

from utils.engine import (
    SOURCE_LIBREOFFICE, SOURCE_MS_OFFICE, detect_engine, find_libreoffice,
)

_LO_FILTER = {".docx": "pdf:writer_pdf_Export", ".pptx": "pdf:impress_pdf_Export"}


def _lo_convert(path: Path, out_dir: Path, timeout: int = 120) -> None:
    lo = find_libreoffice()
    if not lo:
        raise RuntimeError("LibreOffice não encontrado.")
    subprocess.run(
        [lo, "--headless", "--convert-to", _LO_FILTER[path.suffix.lower()],
         "--outdir", str(out_dir), str(path)],
        check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=timeout,
    )


def _office_convert(path: Path, out_dir: Path) -> None:
    import pythoncom
    import win32com.client

    pdf = out_dir / (path.stem + ".pdf")
    pythoncom.CoInitialize()
    try:
        if path.suffix.lower() == ".docx":
            app = win32com.client.DispatchEx("Word.Application")
            app.Visible = False
            app.DisplayAlerts = 0
            try:
                doc = app.Documents.Open(str(path), ReadOnly=True)
                doc.ExportAsFixedFormat(str(pdf), 17)  # wdExportFormatPDF
                doc.Close(False)
            finally:
                app.Quit()
        else:
            app = win32com.client.DispatchEx("PowerPoint.Application")
            try:
                pres = app.Presentations.Open(str(path), True, False, False)  # ReadOnly, sem janela
                pres.SaveAs(str(pdf), 32)  # ppSaveAsPDF
                pres.Close()
            finally:
                app.Quit()
    finally:
        pythoncom.CoUninitialize()


def convert_to_pdf(path, out_dir=None, prefer: Optional[str] = None) -> str:
    """
    Converte .docx/.pptx em PDF (<out_dir>/<stem>.pdf).
    Retorna o source usado. Levanta exceção se nenhum motor conseguir.
    """
    path = Path(path).resolve()
    if not path.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {path}")
    if path.suffix.lower() not in _LO_FILTER:
        raise ValueError(f"Extensão não suportada: {path.suffix}")
    out_dir = Path(out_dir).resolve() if out_dir else path.parent
    out_dir.mkdir(parents=True, exist_ok=True)

    source = detect_engine(prefer)
    if source == SOURCE_MS_OFFICE:
        try:
            _office_convert(path, out_dir)
            if (out_dir / (path.stem + ".pdf")).exists():
                return SOURCE_MS_OFFICE
        except Exception as e:
            print(f"[converter] Office falhou ({e}); tentando LibreOffice")
        if not find_libreoffice():
            raise RuntimeError("Falha no Microsoft Office e LibreOffice indisponível.")
        source = SOURCE_LIBREOFFICE

    _lo_convert(path, out_dir)
    if not (out_dir / (path.stem + ".pdf")).exists():
        raise RuntimeError(f"LibreOffice não gerou o PDF em {out_dir}")
    return SOURCE_LIBREOFFICE
