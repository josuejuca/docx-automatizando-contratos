# utils/office_pdf.py
# Compat: mantém a API antiga (bool) usada por app/laudo_pptx.py, agora via utils.converter.
from pathlib import Path

from utils.converter import convert_to_pdf


def convert_pptx_to_pdf(pptx_path: Path, out_dir: Path = None, timeout: int = 60) -> bool:
    """Converte PPTX em PDF; True se o PDF foi gerado."""
    pptx_path = Path(pptx_path).resolve()
    if not pptx_path.exists():
        raise FileNotFoundError(f"Arquivo PPTX não encontrado: {pptx_path}")
    out_dir = Path(out_dir) if out_dir else pptx_path.parent
    try:
        convert_to_pdf(pptx_path, out_dir)
    except Exception as e:
        print("Erro na conversão:", e)
        return False
    return (out_dir / (pptx_path.stem + ".pdf")).exists()
