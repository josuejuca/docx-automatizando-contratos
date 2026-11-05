# Entrypoint Windows: prefere microsoft-office (Word/PowerPoint), mas cai em libreoffice automaticamente se faltar.
# uvicorn app_windows:app --host 0.0.0.0 --port 8000
import app_core
from app_core import app  # noqa: F401

app_core.PREFER = "microsoft-office"

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)
