# utils/office_pdf.py
import subprocess
import shlex
from pathlib import Path

def convert_pptx_to_pdf(pptx_path: Path, out_dir: Path = None, timeout: int = 60) -> bool:
    """
    Converte um PPTX em PDF usando LibreOffice headless.
    - pptx_path: caminho para o arquivo PPTX
    - out_dir: pasta de saída (default = mesma pasta do pptx)
    - timeout: tempo máximo em segundos
    Retorna True se gerou o PDF, False caso contrário.
    """
    pptx_path = Path(pptx_path).resolve()
    if not pptx_path.exists():
        raise FileNotFoundError(f"Arquivo PPTX não encontrado: {pptx_path}")

    out_dir = Path(out_dir) if out_dir else pptx_path.parent
    out_dir.mkdir(parents=True, exist_ok=True)

    cmd = f'libreoffice --headless --convert-to pdf:impress_pdf_Export --outdir {shlex.quote(str(out_dir))} {shlex.quote(str(pptx_path))}'

    try:
        subprocess.run(
            cmd,
            shell=True,
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=timeout
        )
    except subprocess.CalledProcessError as e:
        print("Erro na conversão:", e.stderr.decode(errors="ignore"))
        return False
    except subprocess.TimeoutExpired:
        print(f"Conversão ultrapassou {timeout}s.")
        return False

    pdf_path = out_dir / (pptx_path.stem + ".pdf")
    return pdf_path.exists()
