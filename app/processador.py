"""
processador.py
Pipeline completo para criação da planilha de rateio no Google Drive.

Fluxo:
  1. Extrai id_relatorio e ug do JSON retornado pelo Gemini
  2. Lê a aba dim_relacao_ugs da planilha principal (já existente)
  3. Baixa Gestão de Leads do SharePoint e filtra pela UG do relatório
  4. Cria nova planilha no Drive: rateio_{id_relatorio}
  5. Popula as abas: dim_relacao_ugs, fato_info_relatorio,
     fato_historico_3m, agg_resumo_3m, fato_resumo_saldo, Gestão de Leads
"""

import io
import requests
import pandas as pd
import gspread

from config import GOOGLE_SHEETS_CREDENTIALS, PLANILHA_PRINCIPAL_ID, SHAREPOINT_URL, DRIVE_FOLDER_ID

# Ordem das abas na nova planilha
ABAS_GEMINI = [
    "dim_relacao_ugs",
    "fato_info_relatorio",
    "fato_historico_3m",
    "agg_resumo_3m",
    "fato_resumo_saldo",
    "fato_historico_13m",
]

# Abas centrais (vivem na planilha principal, acumulam histórico entre relatórios)
ABA_CENTRAL_USINAS_CNPJ = "dim_usinas_cnpj"
ABA_CENTRAL_CLIENTE_MENSAL = "fato_cliente_mensal"
ABA_CENTRAL_SALDO_ATUAL = "fato_saldo_atual"
ABA_CENTRAL_LEADS_ATUAL = "fato_leads_atual"

# Status possíveis da coluna "Status" (coluna Y) da Gestão de Leads do SharePoint
STATUS_COMPENSANDO = ("compensando", "primeiro faturamento")
STATUS_AGUARDANDO_COMPENSACAO = "aguardando compensação"
STATUS_AGUARDANDO_RATEIO = "aguardando rateio"
STATUS_TROCA_TITULARIDADE = "troca de titularidade"

# A Gestão de Leads tem outros status além desses (ex.: "Contrato em Assinatura" — cliente
# ainda nem foi codificado pela Coelba) que não representam demanda real na usina e não
# devem contar em nenhum indicador.
STATUS_RELEVANTES = set(STATUS_COMPENSANDO) | {
    STATUS_AGUARDANDO_COMPENSACAO, STATUS_AGUARDANDO_RATEIO, STATUS_TROCA_TITULARIDADE,
}


# ==========================================
# FUNÇÕES INTERNAS
# ==========================================

def _ler_dim_relacao_ugs(gc: gspread.Client) -> pd.DataFrame:
    """Lê a aba dim_relacao_ugs da planilha principal."""
    print("  Lendo dim_relacao_ugs da planilha principal...")
    try:
        planilha = gc.open_by_key(PLANILHA_PRINCIPAL_ID)
        ws = planilha.worksheet("dim_relacao_ugs")
        valores = ws.get_all_values()
        if not valores or len(valores) < 2:
            print("  dim_relacao_ugs: nenhuma linha encontrada.")
            return pd.DataFrame()
        cabecalho = valores[0]
        linhas = valores[1:]
        df = pd.DataFrame(linhas, columns=cabecalho)
        # Remove colunas sem nome (cabeçalho vazio ou duplicado)
        df = df.loc[:, df.columns.str.strip() != ""]
        df = df.fillna("")
        print(f"  dim_relacao_ugs: {len(df)} linha(s) encontrada(s).")
        return df
    except gspread.exceptions.WorksheetNotFound:
        print("  [aviso] Aba 'dim_relacao_ugs' não encontrada na planilha principal. Será criada vazia.")
        return pd.DataFrame()


def _ler_dim_usinas_cnpj(gc: gspread.Client) -> pd.DataFrame:
    """Lê a aba dim_usinas_cnpj (cadastro manual usina -> CNPJ) da planilha principal."""
    print("  Lendo dim_usinas_cnpj da planilha principal...")
    try:
        planilha = gc.open_by_key(PLANILHA_PRINCIPAL_ID)
        ws = planilha.worksheet("dim_usinas_cnpj")
        valores = ws.get_all_values()
        if not valores or len(valores) < 2:
            print("  dim_usinas_cnpj: nenhuma linha encontrada.")
            return pd.DataFrame(columns=["usina", "cnpj", "ug"])
        df = pd.DataFrame(valores[1:], columns=valores[0])
        df = df.loc[:, df.columns.str.strip() != ""]
        print(f"  dim_usinas_cnpj: {len(df)} linha(s) encontrada(s).")
        return df
    except gspread.exceptions.WorksheetNotFound:
        print("  [aviso] Aba 'dim_usinas_cnpj' não encontrada. Nenhum CNPJ será associado.")
        return pd.DataFrame(columns=["usina", "cnpj", "ug"])


def _resolver_usina(df_dim: pd.DataFrame, ug_codigo: int) -> str:
    """Resolve o nome da usina a partir do código da UG, usando dim_relacao_ugs."""
    if df_dim.empty or "ug" not in df_dim.columns or "usina" not in df_dim.columns:
        return ""

    def _to_int(v):
        try:
            return int(str(v).replace(" ", "").replace(".", ""))
        except Exception:
            return None

    df_dim = df_dim.copy()
    df_dim["_ug_int"] = df_dim["ug"].apply(_to_int)
    linha = df_dim[df_dim["_ug_int"] == ug_codigo]
    if linha.empty:
        return ""
    return str(linha["usina"].iloc[0]).strip()


def _resolver_cnpj(df_usinas_cnpj: pd.DataFrame, usina: str) -> str:
    """Resolve o CNPJ/empresa titular de uma usina, usando dim_usinas_cnpj."""
    if df_usinas_cnpj.empty or not usina or "usina" not in df_usinas_cnpj.columns:
        return ""
    match = df_usinas_cnpj[df_usinas_cnpj["usina"].str.strip().str.lower() == usina.strip().lower()]
    if match.empty:
        return ""
    return str(match["cnpj"].iloc[0]).strip()


def _buscar_gestao_leads(ug_codigo: int) -> pd.DataFrame:
    """Baixa a planilha do SharePoint e filtra pela UG do relatório."""
    print(f"  Baixando Gestão de Leads do SharePoint para UG {ug_codigo}...")
    resposta = requests.get(SHAREPOINT_URL, timeout=60)
    if resposta.status_code != 200:
        raise RuntimeError(
            f"Erro ao baixar planilha do SharePoint. Código HTTP: {resposta.status_code}"
        )

    df = pd.read_excel(
        io.BytesIO(resposta.content),
        engine="openpyxl",
        sheet_name="Gestão de Leads",
        skiprows=2,
        usecols="B:N, W:Y, AD:AF",
    )

    df_filtrado = df[df["Unidade Geradora"] == ug_codigo].copy()
    print(f"  {len(df_filtrado)} linha(s) encontrada(s) para UG {ug_codigo}.")
    return df_filtrado.fillna("")


def _localizar_colunas_leads(df: pd.DataFrame) -> dict:
    """Localiza as colunas-chave da Gestão de Leads (código do cliente, status, consumo contratado)."""
    col_codigo = next(
        (c for c in df.columns if "código do cliente coelba" in c.lower()
         or "codigo do cliente coelba" in c.lower()),
        next((c for c in df.columns if "código" in c.lower() or "codigo" in c.lower()), None)
    )
    col_compensavel = next(
        # "compens" (sem sufixo) para casar tanto com "compensável" quanto "compensavel" — o
        # acento em "á" quebrava a comparação com "compensav" (a e á são caracteres diferentes).
        (c for c in df.columns if "compens" in c.lower() and "blue" in c.lower()), None
    )
    # "status" exato (evita casar com "Sub-Status", que é uma coluna diferente).
    col_status = next((c for c in df.columns if c.strip().lower() == "status"), None)
    return {"codigo": col_codigo, "compensavel": col_compensavel, "status": col_status}


def _gerar_resumo(dados_gemini: dict, ug_codigo: int, df_leads: pd.DataFrame) -> pd.DataFrame:
    """
    Monta o DataFrame da aba 'Resumo' com os indicadores principais.

    Ocupação passa a somar o consumo_3m de TODAS as unidades presentes na Gestão de Leads
    da usina (fonte da verdade de quem pertence à usina) — não só as que aparecem no
    agg_resumo_3m do relatório. Quando uma unidade não tem consumo_3m no relatório, usa o
    consumo contratado ("Consumo compensável Blue") como aproximação.
    """

    def _to_int(v):
        try:
            return int(str(v).replace(" ", "").replace(".", ""))
        except Exception:
            return None

    def _to_float(v):
        try:
            return float(str(v).replace(",", "."))
        except Exception:
            return 0.0

    # ── agg_resumo_3m: geração média da UG + lookup de consumo_3m por cliente ──
    agg = dados_gemini.get("agg_resumo_3m", [])
    if isinstance(agg, dict):
        agg = [agg]
    df_agg = pd.DataFrame(agg).fillna(0) if agg else pd.DataFrame()

    consumo_3m_lookup: dict[int, float] = {}
    geracao_media = 0.0
    if not df_agg.empty and "codigo_cliente" in df_agg.columns:
        for _, row in df_agg.iterrows():
            k = _to_int(row.get("codigo_cliente", ""))
            if k is not None:
                consumo_3m_lookup[k] = _to_float(row.get("media_consumo_3m_kwh", 0))
                if k == ug_codigo:
                    geracao_media = _to_float(row.get("media_injecao_3m_kwh", 0))

    # ── Ocupação + Compensando + Aguardando Compensação + Aguardando Rateio ────
    # (a partir da Gestão de Leads — fonte da verdade de quem pertence à usina)
    ocupacao = compensando = aguardando_compensacao = aguardando_rateio = troca_titularidade = 0.0
    cols = _localizar_colunas_leads(df_leads) if not df_leads.empty else {}

    if not df_leads.empty and cols.get("codigo"):
        for _, row in df_leads.iterrows():
            status = str(row.get(cols["status"], "")).strip().lower() if cols.get("status") else ""
            if status not in STATUS_RELEVANTES:
                continue

            k = _to_int(row.get(cols["codigo"], ""))
            contratado = _to_float(row.get(cols["compensavel"], 0)) if cols.get("compensavel") else 0.0
            consumo_3m = consumo_3m_lookup[k] if k is not None and k in consumo_3m_lookup else contratado

            ocupacao += consumo_3m
            if status in STATUS_COMPENSANDO:
                compensando += consumo_3m
            elif status == STATUS_AGUARDANDO_COMPENSACAO:
                aguardando_compensacao += contratado
            elif status == STATUS_AGUARDANDO_RATEIO:
                aguardando_rateio += contratado
            elif status == STATUS_TROCA_TITULARIDADE:
                troca_titularidade += contratado

    percentual_ocupado = round((ocupacao / geracao_media * 100), 2) if geracao_media else 0.0

    # ── fato_resumo_saldo ─────────────────────────────────────────────────────
    saldo_raw = dados_gemini.get("fato_resumo_saldo", [])
    if isinstance(saldo_raw, dict):
        saldo_raw = [saldo_raw]
    df_saldo = pd.DataFrame(saldo_raw).fillna(0) if saldo_raw else pd.DataFrame()

    saldo_beneficiarias = 0.0
    saldo_geradora = 0.0

    if not df_saldo.empty and "codigo_cliente" in df_saldo.columns:
        df_saldo["_ug_int"] = df_saldo["codigo_cliente"].apply(_to_int)

        # Busca flexível: aceita variações de nome retornadas pelo Gemini
        col_saldo = next(
            (c for c in df_saldo.columns if "saldo" in c.lower()),
            None
        )
        if col_saldo:
            df_saldo["_saldo"] = df_saldo[col_saldo].apply(_to_float)
        else:
            df_saldo["_saldo"] = 0.0

        saldo_geradora = float(
            df_saldo.loc[df_saldo["_ug_int"] == ug_codigo, "_saldo"]
            .sum()
        )
        saldo_beneficiarias = float(
            df_saldo.loc[df_saldo["_ug_int"] != ug_codigo, "_saldo"]
            .sum()
        )

    meses_credito = round(saldo_beneficiarias / ocupacao, 2) if ocupacao else 0.0

    linhas = [
        {"Indicador": "Geração Média Usina (kWh)",       "Valor": geracao_media},
        {"Indicador": "Ocupação (kWh)",                   "Valor": ocupacao},
        {"Indicador": "Percentual Ocupado (%)",           "Valor": percentual_ocupado},
        {"Indicador": "Saldo Beneficiárias (kWh)",        "Valor": saldo_beneficiarias},
        {"Indicador": "Meses de Crédito na Usina",        "Valor": meses_credito},
        {"Indicador": "Saldo na Unidade Geradora (kWh)",  "Valor": saldo_geradora},
        {"Indicador": "Compensando (kWh)",                "Valor": compensando},
        {"Indicador": "Aguardando Compensação (kWh)",     "Valor": aguardando_compensacao},
        {"Indicador": "Aguardando Rateio (kWh)",          "Valor": aguardando_rateio},
        {"Indicador": "Troca de Titularidade (kWh)",      "Valor": troca_titularidade},
    ]
    return pd.DataFrame(linhas)


def _enriquecer_gestao_leads(df: pd.DataFrame, dados_gemini: dict, ug_codigo: int) -> pd.DataFrame:
    """
    Adiciona as colunas de análise de rateio ao DataFrame de Gestão de Leads.
    """
    if df.empty:
        return df

    df = df.copy()

    def _toint(v):
        try:
            return int(str(v).replace(" ", "").replace(".", ""))
        except Exception:
            return None

    def _tofloat(v):
        try:
            return float(str(v).replace(",", "."))
        except Exception:
            return 0.0

    # ── Lookup agg_resumo_3m ──────────────────────────────────────────────────
    agg = dados_gemini.get("agg_resumo_3m", [])
    if isinstance(agg, dict):
        agg = [agg]
    df_agg = pd.DataFrame(agg).fillna(0) if agg else pd.DataFrame()

    consumo_lookup: dict[int, float] = {}  # codigo -> media_consumo_3m_kwh
    geracao_media = 0.0

    if not df_agg.empty and "codigo_cliente" in df_agg.columns:
        for _, row in df_agg.iterrows():
            k = _toint(row.get("codigo_cliente", ""))
            if k is not None:
                consumo_lookup[k] = _tofloat(row.get("media_consumo_3m_kwh", 0))
                if k == ug_codigo:
                    geracao_media = _tofloat(row.get("media_injecao_3m_kwh", 0))

    # ── Lookup fato_resumo_saldo ────────────────────────────────────────────
    saldo_raw = dados_gemini.get("fato_resumo_saldo", [])
    if isinstance(saldo_raw, dict):
        saldo_raw = [saldo_raw]
    df_saldo_src = pd.DataFrame(saldo_raw).fillna(0) if saldo_raw else pd.DataFrame()

    saldo_lookup: dict[int, float] = {}  # codigo -> saldo_credito_acumulado
    if not df_saldo_src.empty and "codigo_cliente" in df_saldo_src.columns:
        # Busca flexível: aceita variações de nome retornadas pelo Gemini
        col_saldo = next(
            (c for c in df_saldo_src.columns if "saldo" in c.lower()),
            None
        )
        for _, row in df_saldo_src.iterrows():
            k = _toint(row.get("codigo_cliente", ""))
            if k is not None:
                saldo_lookup[k] = _tofloat(row.get(col_saldo, 0)) if col_saldo else 0.0

    # ── Localiza colunas-chave no df_leads ────────────────────────────────────
    col_codigo = next(
        (c for c in df.columns if "código do cliente coelba" in c.lower()
         or "codigo do cliente coelba" in c.lower()),
        next((c for c in df.columns if "código" in c.lower() or "codigo" in c.lower()), None)
    )
    col_compensavel = next(
        # "compens" (sem sufixo) para casar tanto com "compensável" quanto "compensavel" — o
        # acento em "á" quebrava a comparação com "compensav" (a e á são caracteres diferentes).
        (c for c in df.columns if "compens" in c.lower() and "blue" in c.lower()), None
    )

    def _codigo_int(row):
        if col_codigo:
            return _toint(row.get(col_codigo, ""))
        return None

    def _compensavel(row):
        if col_compensavel:
            return _tofloat(row.get(col_compensavel, 0))
        return 0.0

    # ── 1. Consumo 3m ────────────────────────────────────────────────────────
    consumo_3m = []
    for _, row in df.iterrows():
        k = _codigo_int(row)
        if k is not None and k in consumo_lookup:
            consumo_3m.append(consumo_lookup[k])
        else:
            consumo_3m.append(_compensavel(row))  # cliente novo: usa Consumo compensavel Blue
    df["Consumo 3m"] = consumo_3m

    # ── 2. Desvio Saldo ─────────────────────────────────────────────────────
    def calc_desvio(row):
        comp = _compensavel(row)
        c3m = row["Consumo 3m"]
        # resultado em percentual: positivo = cliente consumiu mais do que contratou
        return round((c3m - comp) / comp * 100, 2) if comp else 0.0
    df["Desvio (%)"] = df.apply(calc_desvio, axis=1)

    # ── 3. Saldo ────────────────────────────────────────────────────────────
    saldo_col = []
    for _, row in df.iterrows():
        k = _codigo_int(row)
        saldo_col.append(saldo_lookup.get(k, 0.0) if k is not None else 0.0)
    df["Saldo"] = saldo_col

    # ── 4. Meses de Crédito ───────────────────────────────────────────────────
    df["Meses de Crédito"] = df.apply(
        lambda r: round(r["Saldo"] / r["Consumo 3m"], 2) if r["Consumo 3m"] else 0.0, axis=1
    )

    # ── 5. Rateio Mensal Estável ──────────────────────────────────────────────
    df["Rateio Mensal Estável"] = df["Consumo 3m"].apply(
        lambda c: round(c / geracao_media, 4) if geracao_media else 0.0
    )

    # ── 6. Rateio Corretivo ────────────────────────────────────────────────────
    def calc_corretivo(row):
        meses = row["Meses de Crédito"]
        c3m   = row["Consumo 3m"]
        saldo = row["Saldo"]
        if not geracao_media:
            return 0.0
        if meses < 2:
            return round((c3m * 4 - saldo) / geracao_media, 4)
        elif meses < 4:
            return round(c3m / geracao_media, 4)
        else:
            return 0.0
    df["Rateio Corretivo"] = df.apply(calc_corretivo, axis=1)

    # ── 7. Rateio Normalizado ─────────────────────────────────────────────────
    soma = df["Rateio Corretivo"].sum()
    df["Rateio Normalizado"] = df["Rateio Corretivo"].apply(
        lambda x: round(x / soma, 4) if soma else 0.0
    )

    # ── 8. Meses de Crédito Após Rateio ───────────────────────────────────────
    def calc_meses_apos(row):
        c3m  = row["Consumo 3m"]
        saldo = row["Saldo"]
        rn   = row["Rateio Normalizado"]
        return round(((rn * geracao_media) - c3m + saldo) / c3m, 2) if c3m else 0.0
    df["Meses de Crédito Após Rateio"] = df.apply(calc_meses_apos, axis=1)

    print(f"  Gestão de Leads enriquecida: {len(df)} linha(s), 8 colunas adicionadas.")
    return df


def _gravar_aba(planilha: gspread.Spreadsheet, nome_aba: str, df: pd.DataFrame):
    """Adiciona a aba à planilha e grava o DataFrame."""
    n_linhas = max(len(df) + 20, 200)
    ws = planilha.add_worksheet(title=nome_aba, rows=str(n_linhas), cols="30")
    if not df.empty:
        ws.update([df.columns.tolist()] + df.values.tolist())
    print(f"  [sheets] '{nome_aba}' gravada — {len(df)} linha(s).")
    return ws


# ==========================================
# ABAS CENTRAIS (histórico consolidado entre relatórios)
# ==========================================

COLUNAS_FATO_CLIENTE_MENSAL = [
    "usina", "cnpj", "mes_referencia", "codigo_cliente",
    "energia_consumida_kwh", "energia_injetada_kwh", "energia_faturada_kwh",
    "kwh_compensado", "credito_kwh", "periodo_relatorio", "id_relatorio_origem",
]

COLUNAS_FATO_SALDO_ATUAL = [
    "usina", "cnpj", "codigo_cliente", "percentual_compensacao",
    "saldo_credito_acumulado", "data_relatorio", "id_relatorio_origem",
]


def _extrair_periodo_relatorio(id_relatorio: str) -> str:
    """
    Extrai o período final (AAAAMM) do id_relatorio, formato {ug}_{ano_mes_inicial}_{ano_mes_final}.
    Usado para saber qual de dois relatórios da mesma usina é o mais recente, independente
    da ordem em que foram processados (ex.: alguém sobe um relatório antigo depois de um novo).
    """
    partes = str(id_relatorio).split("_")
    return partes[-1].strip() if partes else ""


def _montar_fato_cliente_mensal(dados_gemini: dict, usina: str, cnpj: str, id_relatorio: str) -> pd.DataFrame:
    """Monta as linhas da aba central 'fato_cliente_mensal' a partir de fato_historico_13m."""
    linhas = dados_gemini.get("fato_historico_13m", [])
    if isinstance(linhas, dict):
        linhas = [linhas]
    if not linhas:
        return pd.DataFrame(columns=COLUNAS_FATO_CLIENTE_MENSAL)

    df = pd.DataFrame(linhas).fillna(0)
    for col in ["mes_referencia", "codigo_cliente", "energia_consumida_kwh",
                "energia_injetada_kwh", "energia_faturada_kwh", "kwh_compensado", "credito_kwh"]:
        if col not in df.columns:
            df[col] = 0

    df["usina"] = usina
    df["cnpj"] = cnpj
    df["periodo_relatorio"] = _extrair_periodo_relatorio(id_relatorio)
    df["id_relatorio_origem"] = id_relatorio
    return df[COLUNAS_FATO_CLIENTE_MENSAL]


def _montar_fato_saldo_atual(dados_gemini: dict, usina: str, cnpj: str, id_relatorio: str, data_relatorio: str) -> pd.DataFrame:
    """Monta as linhas da aba central 'fato_saldo_atual' a partir de fato_resumo_saldo."""
    saldo_raw = dados_gemini.get("fato_resumo_saldo", [])
    if isinstance(saldo_raw, dict):
        saldo_raw = [saldo_raw]
    if not saldo_raw:
        return pd.DataFrame(columns=COLUNAS_FATO_SALDO_ATUAL)

    df = pd.DataFrame(saldo_raw).fillna(0)
    if "codigo_cliente" not in df.columns:
        return pd.DataFrame(columns=COLUNAS_FATO_SALDO_ATUAL)

    col_saldo = next((c for c in df.columns if "saldo" in c.lower()), None)
    col_perc = next(
        (c for c in df.columns if "percentual" in c.lower() or "compensacao" in c.lower() or "compensação" in c.lower()),
        None
    )

    out = pd.DataFrame()
    out["codigo_cliente"] = df["codigo_cliente"]
    out["percentual_compensacao"] = df[col_perc] if col_perc else 0
    out["saldo_credito_acumulado"] = df[col_saldo] if col_saldo else 0
    out["usina"] = usina
    out["cnpj"] = cnpj
    out["data_relatorio"] = data_relatorio
    out["id_relatorio_origem"] = id_relatorio
    return out[COLUNAS_FATO_SALDO_ATUAL]


COLUNAS_FATO_LEADS_ATUAL = [
    "usina", "cnpj", "codigo_cliente", "status", "consumo_compensavel_blue",
    "data_relatorio", "id_relatorio_origem",
]


def _montar_fato_leads_atual(df_leads: pd.DataFrame, usina: str, cnpj: str, id_relatorio: str,
                              data_relatorio: str) -> pd.DataFrame:
    """
    Monta as linhas da aba central 'fato_leads_atual' — snapshot de status e consumo
    contratado por cliente, a partir da Gestão de Leads (fonte da verdade de quem
    pertence à usina, incluindo unidades ainda sem histórico de faturamento).
    """
    if df_leads.empty:
        return pd.DataFrame(columns=COLUNAS_FATO_LEADS_ATUAL)

    cols = _localizar_colunas_leads(df_leads)
    if not cols.get("codigo"):
        return pd.DataFrame(columns=COLUNAS_FATO_LEADS_ATUAL)

    out = pd.DataFrame()
    out["codigo_cliente"] = df_leads[cols["codigo"]]
    out["status"] = df_leads[cols["status"]] if cols.get("status") else ""
    out["consumo_compensavel_blue"] = df_leads[cols["compensavel"]] if cols.get("compensavel") else 0
    out["usina"] = usina
    out["cnpj"] = cnpj
    out["data_relatorio"] = data_relatorio
    out["id_relatorio_origem"] = id_relatorio
    return out[COLUNAS_FATO_LEADS_ATUAL]


def _upsert_central_tab(gc: gspread.Client, nome_aba: str, df_novo: pd.DataFrame, chave_cols: list,
                         ordenar_por: str = None):
    """
    Faz upsert (por chave) de df_novo dentro da aba `nome_aba` da planilha principal.
    Lê o conteúdo atual, concatena com os dados novos, remove duplicatas pela chave
    (mantendo uma versão) e regrava a aba inteira.

    `ordenar_por`: coluna que identifica qual versão é mais recente (ex.: período do
    relatório, AAAAMM). Se informada, o DataFrame é ordenado por ela ANTES do dedup, para
    que a linha mantida seja sempre a de período mais recente — não a última processada.
    Sem isso, subir um relatório antigo depois de um mais novo sobrescreveria o dado bom
    com o antigo, só por ter sido processado por último.
    """
    if df_novo.empty:
        print(f"  [central] Nada para gravar em '{nome_aba}'.")
        return

    planilha = gc.open_by_key(PLANILHA_PRINCIPAL_ID)
    ws = planilha.worksheet(nome_aba)
    valores = ws.get_all_values()

    if valores and len(valores) >= 1:
        cabecalho = valores[0]
        linhas = valores[1:]
        df_existente = pd.DataFrame(linhas, columns=cabecalho) if linhas else pd.DataFrame(columns=cabecalho)
    else:
        df_existente = pd.DataFrame(columns=df_novo.columns.tolist())

    # Normaliza para string em ambos os lados para permitir dedup consistente.
    df_novo_str = df_novo.astype(str)
    df_existente = df_existente.reindex(columns=df_novo_str.columns, fill_value="")

    df_final = pd.concat([df_existente, df_novo_str], ignore_index=True)
    if ordenar_por and ordenar_por in df_final.columns:
        df_final = df_final.sort_values(by=ordenar_por, kind="stable")
    df_final = df_final.drop_duplicates(subset=chave_cols, keep="last")
    df_final = df_final.sort_values(by=chave_cols).reset_index(drop=True)

    ws.clear()
    ws.update([df_final.columns.tolist()] + df_final.values.tolist())
    print(f"  [central] '{nome_aba}' atualizada — {len(df_final)} linha(s) total ({len(df_novo)} nova(s)/atualizada(s)).")


# ==========================================
# PIPELINE PRINCIPAL
# ==========================================

def executar_pipeline(dados_gemini: dict, pdf_bytes: bytes = None, nome_arquivo: str = None) -> tuple[str, str]:
    """
    Executa o pipeline completo.

    Parâmetros
    ----------
    dados_gemini : dict
        JSON retornado pelo Gemini com as 5 chaves principais.
    pdf_bytes, nome_arquivo : opcional
        Conteúdo e nome do PDF original — se informados, o relatório é registrado em
        'relatorios_carregados' e o PDF é salvo na pasta Relatorios_PDF do Drive
        (permite depois listar e cancelar relatórios carregados por engano).

    Retorna
    -------
    (nome_planilha, url) : tuple[str, str]
        Nome e URL da planilha criada no Google Drive.
    """

    # ── Extrai metadados do JSON ────────────────────────────────────────────
    info = dados_gemini.get("fato_info_relatorio", [])
    if isinstance(info, dict):
        info = [info]
    if not info:
        raise RuntimeError("JSON do Gemini não contém 'fato_info_relatorio'.")

    id_relatorio = str(info[0].get("id_relatorio", "")).strip()
    if not id_relatorio:
        raise RuntimeError("Campo 'id_relatorio' ausente ou vazio em 'fato_info_relatorio'.")

    ug_raw = info[0].get("ug", "")
    try:
        ug_codigo = int(str(ug_raw).replace(" ", "").replace(".", ""))
    except (ValueError, TypeError):
        raise RuntimeError(f"UG inválida no JSON do Gemini: '{ug_raw}'")

    print(f"\n  id_relatorio : {id_relatorio}")
    print(f"  UG           : {ug_codigo}")

    gc = gspread.service_account(filename=GOOGLE_SHEETS_CREDENTIALS)

    # ── 1. Lê dim_relacao_ugs da planilha principal ─────────────────────────
    df_dim = _ler_dim_relacao_ugs(gc)

    # ── 2. Baixa Gestão de Leads do SharePoint filtrado pela UG ─────────────
    df_leads = _buscar_gestao_leads(ug_codigo)

    # ── 1b. Resolve usina/CNPJ e atualiza as abas centrais (histórico acumulado) ─
    usina = _resolver_usina(df_dim, ug_codigo)
    df_usinas_cnpj = _ler_dim_usinas_cnpj(gc)
    cnpj = _resolver_cnpj(df_usinas_cnpj, usina)

    if not usina:
        print(f"  [aviso] Não foi possível resolver a usina para UG {ug_codigo} em dim_relacao_ugs. Abas centrais não serão atualizadas.")
    else:
        if not cnpj:
            print(f"  [aviso] Usina '{usina}' sem CNPJ cadastrado em dim_usinas_cnpj. Gravando com CNPJ em branco.")
        else:
            print(f"  Usina: {usina} | CNPJ: {cnpj}")

        # Período (AAAAMM) extraído do id_relatorio — usado para saber qual versão é mais
        # recente no upsert, ao invés de confiar na ordem em que os relatórios são subidos.
        data_relatorio = _extrair_periodo_relatorio(id_relatorio)

        df_fato_mensal = _montar_fato_cliente_mensal(dados_gemini, usina, cnpj, id_relatorio)
        _upsert_central_tab(
            gc, ABA_CENTRAL_CLIENTE_MENSAL, df_fato_mensal,
            chave_cols=["usina", "codigo_cliente", "mes_referencia"],
            ordenar_por="periodo_relatorio",
        )

        df_saldo_atual = _montar_fato_saldo_atual(dados_gemini, usina, cnpj, id_relatorio, data_relatorio)
        _upsert_central_tab(
            gc, ABA_CENTRAL_SALDO_ATUAL, df_saldo_atual,
            chave_cols=["usina", "codigo_cliente"],
            ordenar_por="data_relatorio",
        )

        df_leads_central = _montar_fato_leads_atual(df_leads, usina, cnpj, id_relatorio, data_relatorio)
        _upsert_central_tab(
            gc, ABA_CENTRAL_LEADS_ATUAL, df_leads_central,
            chave_cols=["usina", "codigo_cliente"],
            ordenar_por="data_relatorio",
        )

    # ── 3. Cria nova planilha no Drive ───────────────────────────────────────
    nome_planilha = f"rateio_{id_relatorio}"
    print(f"\n  Criando planilha '{nome_planilha}' no Google Drive...")

    if DRIVE_FOLDER_ID:
        nova_planilha = gc.create(nome_planilha, folder_id=DRIVE_FOLDER_ID)
    else:
        nova_planilha = gc.create(nome_planilha)

    # ── 4. Remove a aba "Sheet1" padrão (requer ao menos 1 aba criada antes) ─
    # Cria a primeira aba útil (dim_relacao_ugs) antes de deletar Sheet1
    print(f"  Populando aba 'dim_relacao_ugs'...")
    ws_dim = nova_planilha.add_worksheet(title="dim_relacao_ugs", rows="1000", cols="30")
    if not df_dim.empty:
        ws_dim.update([df_dim.columns.tolist()] + df_dim.values.tolist())
    print(f"  [sheets] 'dim_relacao_ugs' gravada — {len(df_dim)} linha(s).")

    try:
        ws_default = nova_planilha.worksheet("Sheet1")
        nova_planilha.del_worksheet(ws_default)
        print("  Aba 'Sheet1' padrão removida.")
    except gspread.exceptions.WorksheetNotFound:
        pass  # Já não existe, tudo bem

    # ── 5. Popula as demais abas do Gemini ────────────────────────────────────
    for nome_aba in ABAS_GEMINI[1:]:  # Pula dim_relacao_ugs (já criada)
        linhas = dados_gemini.get(nome_aba, [])
        if isinstance(linhas, dict):
            linhas = [linhas]
        df = pd.DataFrame(linhas).fillna("") if linhas else pd.DataFrame()
        _gravar_aba(nova_planilha, nome_aba, df)

    # ── 6. Enriquece e popula Gestão de Leads ───────────────────────────────────
    print("  Enriquecendo Gestão de Leads com colunas de rateio...")
    df_leads_enriquecido = _enriquecer_gestao_leads(df_leads, dados_gemini, ug_codigo)
    _gravar_aba(nova_planilha, "Gestão de Leads", df_leads_enriquecido)

    # ── 7. Gera e popula aba Resumo ───────────────────────────────────────────
    print("  Calculando aba 'Resumo'...")
    df_resumo = _gerar_resumo(dados_gemini, ug_codigo, df_leads)
    _gravar_aba(nova_planilha, "Resumo", df_resumo)

    url = f"https://docs.google.com/spreadsheets/d/{nova_planilha.id}"
    print(f"\n  ✅ Planilha criada: {url}")

    # ── 8. Registra o relatório carregado (PDF no Drive + linha de controle) ────
    if usina and pdf_bytes and nome_arquivo:
        import registro_relatorios  # import local: evita import circular com este módulo
        print("  Registrando relatório carregado...")
        try:
            hash_pdf = registro_relatorios.calcular_hash(pdf_bytes)
            _, url_pdf = registro_relatorios.upload_pdf_drive(pdf_bytes, nome_arquivo, id_relatorio)
            registro_relatorios.registrar_relatorio(
                gc, id_relatorio, usina, cnpj, str(ug_codigo),
                str(info[0].get("periodo_inicial", "")).strip(), data_relatorio,
                nome_arquivo, hash_pdf, url_pdf, url,
            )
            print(f"  [registro] PDF salvo no Drive e relatório registrado.")
        except Exception as e:
            print(f"  [aviso] Falha ao registrar o relatório (dados centrais já foram gravados normalmente): {e}")

    return nome_planilha, url
