# Entrypoint híbrido: detecta o SO e usa o motor padrão (Linux -> libreoffice, Windows -> microsoft-office).
# uvicorn app_run:app --host 0.0.0.0 --port 8000   |   python app_run.py
import app_core
from app_core import app  # noqa: F401

app_core.PREFER = None  # automático (ou OFFICE_ENGINE, se definido)

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)
