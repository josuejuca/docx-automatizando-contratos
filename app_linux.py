# Entrypoint Linux: prefere libreoffice, mas cai em microsoft-office automaticamente se faltar.
# uvicorn app_linux:app --host 0.0.0.0 --port 8000
import app_core
from app_core import app  # noqa: F401

app_core.PREFER = "libreoffice"
