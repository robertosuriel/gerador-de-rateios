"""
registro_relatorios.py
Rastreamento dos relatórios Coelba já carregados: guarda o PDF original no Drive,
registra usina/período/hash numa aba central e permite cancelar (em cascata) um
relatório carregado por engano.

Mantido separado de processador.py (pipeline de extração) e gestao_creditos.py
(leitura/analytics), no mesmo espírito da separação já existente no projeto.
"""

import hashlib
from datetime import datetime
from pathlib import Path

import gspread
import pandas as pd
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
import io

from processador import (
    PLANILHA_PRINCIPAL_ID,
    DRIVE_FOLDER_ID,
    GOOGLE_SHEETS_CREDENTIALS,
    ABA_CENTRAL_CLIENTE_MENSAL,
    ABA_CENTRAL_SALDO_ATUAL,
    ABA_CENTRAL_LEADS_ATUAL,
    _upsert_central_tab,
)

ABA_REGISTRO = "relatorios_carregados"
NOME_PASTA_PDFS = "Relatorios_PDF"

COLUNAS_REGISTRO = [
    "id_relatorio", "usina", "cnpj", "ug", "periodo_inicial", "periodo_final",
    "nome_arquivo", "hash_pdf", "data_processamento", "url_pdf_drive",
    "url_planilha_auditoria", "status", "motivo_cancelamento", "data_cancelamento",
]

_DRIVE_SCOPES = ["https://www.googleapis.com/auth/drive"]


def _drive_service():
    creds = Credentials.from_service_account_file(GOOGLE_SHEETS_CREDENTIALS, scopes=_DRIVE_SCOPES)
    return build("drive", "v3", credentials=creds)


def calcular_hash(pdf_bytes: bytes) -> str:
    """SHA-256 do conteúdo do PDF — identifica o arquivo exato, independente do nome."""
    return hashlib.sha256(pdf_bytes).hexdigest()


def _ler_registro(gc: gspread.Client) -> pd.DataFrame:
    planilha = gc.open_by_key(PLANILHA_PRINCIPAL_ID)
    ws = planilha.worksheet(ABA_REGISTRO)
    valores = ws.get_all_values()
    if not valores or len(valores) < 2:
        return pd.DataFrame(columns=COLUNAS_REGISTRO)
    return pd.DataFrame(valores[1:], columns=valores[0])


def verificar_duplicado(gc: gspread.Client, hash_pdf: str) -> dict | None:
    """Procura um relatório ATIVO já carregado com o mesmo hash de PDF. None se não houver."""
    df = _ler_registro(gc)
    if df.empty or "hash_pdf" not in df.columns:
        return None
    match = df[(df["hash_pdf"] == hash_pdf) & (df["status"] == "ativo")]
    if match.empty:
        return None
    return match.iloc[-1].to_dict()


def _obter_ou_criar_pasta_pdfs(drive) -> str:
    q = (
        f"name='{NOME_PASTA_PDFS}' and mimeType='application/vnd.google-apps.folder' "
        f"and '{DRIVE_FOLDER_ID}' in parents and trashed=false"
    )
    res = drive.files().list(q=q, fields="files(id,name)").execute()
    achados = res.get("files", [])
    if achados:
        return achados[0]["id"]

    metadata = {
        "name": NOME_PASTA_PDFS,
        "mimeType": "application/vnd.google-apps.folder",
        "parents": [DRIVE_FOLDER_ID],
    }
    pasta = drive.files().create(body=metadata, fields="id").execute()
    return pasta["id"]


def upload_pdf_drive(pdf_bytes: bytes, nome_arquivo: str, id_relatorio: str) -> tuple[str, str]:
    """Sobe o PDF original para a pasta Relatorios_PDF no Drive. Retorna (file_id, url)."""
    drive = _drive_service()
    pasta_id = _obter_ou_criar_pasta_pdfs(drive)

    nome_no_drive = f"{id_relatorio}__{nome_arquivo}"
    media = MediaIoBaseUpload(io.BytesIO(pdf_bytes), mimetype="application/pdf", resumable=False)
    metadata = {"name": nome_no_drive, "parents": [pasta_id]}
    arquivo = drive.files().create(body=metadata, media_body=media, fields="id").execute()

    file_id = arquivo["id"]
    url = f"https://drive.google.com/file/d/{file_id}/view"
    return file_id, url


def registrar_relatorio(gc: gspread.Client, id_relatorio: str, usina: str, cnpj: str, ug: str,
                         periodo_inicial: str, periodo_final: str, nome_arquivo: str, hash_pdf: str,
                         url_pdf: str, url_planilha: str):
    """Grava (upsert por id_relatorio) a linha do relatório na aba de registro."""
    linha = pd.DataFrame([{
        "id_relatorio": id_relatorio,
        "usina": usina,
        "cnpj": cnpj,
        "ug": ug,
        "periodo_inicial": periodo_inicial,
        "periodo_final": periodo_final,
        "nome_arquivo": nome_arquivo,
        "hash_pdf": hash_pdf,
        "data_processamento": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "url_pdf_drive": url_pdf,
        "url_planilha_auditoria": url_planilha,
        "status": "ativo",
        "motivo_cancelamento": "",
        "data_cancelamento": "",
    }])[COLUNAS_REGISTRO]

    _upsert_central_tab(gc, ABA_REGISTRO, linha, chave_cols=["id_relatorio"], ordenar_por="data_processamento")


def listar_relatorios(gc: gspread.Client) -> pd.DataFrame:
    """Lista todos os relatórios registrados (ativos e cancelados), mais recentes primeiro."""
    df = _ler_registro(gc)
    if df.empty:
        return df
    return df.sort_values("data_processamento", ascending=False).reset_index(drop=True)


def _remover_por_id_relatorio(gc: gspread.Client, nome_aba: str, id_relatorio: str) -> int:
    """Remove da aba central todas as linhas com id_relatorio_origem == id_relatorio. Retorna qtd removida."""
    planilha = gc.open_by_key(PLANILHA_PRINCIPAL_ID)
    ws = planilha.worksheet(nome_aba)
    valores = ws.get_all_values()
    if not valores or len(valores) < 2:
        return 0

    df = pd.DataFrame(valores[1:], columns=valores[0])
    if "id_relatorio_origem" not in df.columns:
        return 0

    antes = len(df)
    df_restante = df[df["id_relatorio_origem"] != id_relatorio]
    removidas = antes - len(df_restante)

    if removidas > 0:
        ws.clear()
        ws.update([df_restante.columns.tolist()] + df_restante.values.tolist())

    return removidas


def _extrair_file_id(url: str) -> str | None:
    """Extrai o file_id do Drive de uma URL no formato .../d/{id}/... ou .../d/{id}."""
    if "/d/" not in url:
        return None
    return url.split("/d/", 1)[1].split("/")[0]


def cancelar_relatorio(gc: gspread.Client, id_relatorio: str, motivo: str = "") -> dict:
    """
    Cancela um relatório carregado por engano: remove os dados que ele gerou nas 3 abas
    centrais, move a planilha de auditoria e o PDF para a lixeira do Drive (reversível,
    não apaga de vez), e marca o registro como cancelado.
    """
    df_registro = _ler_registro(gc)
    linha = df_registro[df_registro["id_relatorio"] == id_relatorio]
    if linha.empty:
        raise ValueError(f"Relatório '{id_relatorio}' não encontrado no registro.")
    linha = linha.iloc[0]

    removidas = {
        aba: _remover_por_id_relatorio(gc, aba, id_relatorio)
        for aba in [ABA_CENTRAL_CLIENTE_MENSAL, ABA_CENTRAL_SALDO_ATUAL, ABA_CENTRAL_LEADS_ATUAL]
    }

    # Move planilha de auditoria e PDF para a lixeira do Drive (reversível).
    try:
        drive = _drive_service()
        for url_col in ["url_planilha_auditoria", "url_pdf_drive"]:
            file_id = _extrair_file_id(str(linha.get(url_col, "")))
            if file_id:
                try:
                    drive.files().update(fileId=file_id, body={"trashed": True}).execute()
                except Exception:
                    pass  # já pode ter sido movido/apagado manualmente — não é crítico
    except Exception:
        pass

    # Marca como cancelado no registro (upsert por id_relatorio).
    atualizado = linha.to_dict()
    atualizado["status"] = "cancelado"
    atualizado["motivo_cancelamento"] = motivo
    atualizado["data_cancelamento"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    df_upsert = pd.DataFrame([atualizado])[COLUNAS_REGISTRO]
    _upsert_central_tab(gc, ABA_REGISTRO, df_upsert, chave_cols=["id_relatorio"], ordenar_por="data_processamento")

    return {"id_relatorio": id_relatorio, "linhas_removidas": removidas}
