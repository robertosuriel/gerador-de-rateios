"""
config.py
Ponto único de leitura de configuração (env vars locais via .env, ou st.secrets no
Streamlit Cloud). Nenhum valor sensível fica hardcoded no código — o que estiver
faltando aqui deve ser preenchido em .env (local) ou nos Secrets do app (deploy).
"""

import json
import os
from pathlib import Path

from dotenv import load_dotenv

_RAIZ = Path(__file__).parent.parent
_ENV_PATH = _RAIZ / ".env"
load_dotenv(_ENV_PATH, override=True)

try:
    import streamlit as st
    _secrets = st.secrets
except Exception:
    _secrets = {}


def _config(nome: str, default: str = "") -> str:
    try:
        if nome in _secrets:
            return _secrets[nome]
    except Exception:
        pass
    return os.getenv(nome, default)


GEMINI_API_KEY = _config("GEMINI_API_KEY")
PLANILHA_PRINCIPAL_ID = _config("PLANILHA_PRINCIPAL_ID")
DRIVE_FOLDER_ID = _config("DRIVE_FOLDER_ID")
SHAREPOINT_URL = _config("SHAREPOINT_URL")

GOOGLE_SHEETS_CREDENTIALS = str(_RAIZ / "credentials.json")

# No Streamlit Cloud não há como subir o credentials.json como arquivo — a conta de
# serviço vai nos Secrets (seção [google_credentials]) e reconstruímos o arquivo aqui,
# antes de qualquer módulo tentar abri-lo.
try:
    if "google_credentials" in _secrets:
        with open(GOOGLE_SHEETS_CREDENTIALS, "w", encoding="utf-8") as f:
            json.dump(dict(_secrets["google_credentials"]), f)
except Exception:
    pass
