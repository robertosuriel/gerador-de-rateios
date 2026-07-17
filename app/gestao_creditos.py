"""
gestao_creditos.py
Motor de cálculo dos indicadores de saúde das usinas (ocupação, saldo, meses de
autonomia) e das sugestões de apoio entre usinas do mesmo CNPJ, conforme as
diretrizes de rateio mensal de energia:

  - Alvo: cada cliente (e cada usina como um todo) com ~3 meses de autonomia
    de crédito (faixa saudável: 2 a 4 meses).
  - Ocupação de uma usina não pode passar de 100%.
  - Usinas com >4 meses de autonomia podem apoiar outras usinas do mesmo CNPJ.
  - Clientes com <2 meses de autonomia (prioridade para <1 mês) são críticos.

As funções de cálculo são puras (recebem DataFrames já carregados) para
facilitar testes. `carregar_dados` é a única função que fala com o Google
Sheets, lendo as abas centrais `dim_usinas_cnpj`, `fato_cliente_mensal` e
`fato_saldo_atual` da planilha principal.
"""

import gspread
import pandas as pd

from config import PLANILHA_PRINCIPAL_ID, GOOGLE_SHEETS_CREDENTIALS

# Limiares das diretrizes de rateio (gatilhos de mudança do PDF de referência)
LIMIAR_MESES_CRITICO = 1.0   # abaixo disso, prioridade máxima de apoio
LIMIAR_MESES_MINIMO = 2.0    # abaixo disso, cliente/usina precisa de mais rateio
LIMIAR_MESES_MAXIMO = 4.0    # acima disso, cliente/usina pode ceder rateio
LIMIAR_MESES_ALVO = 3.0      # meta ideal de meses de autonomia


# ==========================================
# CARREGAMENTO
# ==========================================

def _num(serie: pd.Series) -> pd.Series:
    if serie.empty:
        return serie
    return pd.to_numeric(
        serie.astype(str).str.replace(",", ".", regex=False).str.strip(),
        errors="coerce",
    ).fillna(0.0)


# Colunas esperadas de cada aba central — usado como fallback se a leitura vier vazia
# (ex.: dashboard lendo a aba no instante exato entre um ws.clear() e o ws.update() seguinte
# de um _upsert_central_tab em andamento). Sem isso, uma leitura vazia derruba o dashboard
# com KeyError em vez de simplesmente mostrar "sem dados".
COLUNAS_ESPERADAS = {
    "dim_usinas_cnpj": ["usina", "cnpj", "ug"],
    "fato_cliente_mensal": ["usina", "cnpj", "mes_referencia", "codigo_cliente",
                            "energia_consumida_kwh", "energia_injetada_kwh", "energia_faturada_kwh",
                            "kwh_compensado", "credito_kwh", "periodo_relatorio", "id_relatorio_origem"],
    "fato_saldo_atual": ["usina", "cnpj", "codigo_cliente", "percentual_compensacao",
                         "saldo_credito_acumulado", "data_relatorio", "id_relatorio_origem"],
    "fato_leads_atual": ["usina", "cnpj", "codigo_cliente", "status", "consumo_compensavel_blue",
                         "data_relatorio", "id_relatorio_origem"],
}

# Status possíveis da coluna "Status" da Gestão de Leads do SharePoint (mesma convenção de processador.py)
STATUS_COMPENSANDO = ("compensando", "primeiro faturamento")
STATUS_AGUARDANDO_COMPENSACAO = "aguardando compensação"
STATUS_AGUARDANDO_RATEIO = "aguardando rateio"


def _ler_aba(planilha: gspread.Spreadsheet, nome: str) -> pd.DataFrame:
    ws = planilha.worksheet(nome)
    valores = ws.get_all_values()
    colunas_padrao = COLUNAS_ESPERADAS.get(nome, [])

    if not valores:
        return pd.DataFrame(columns=colunas_padrao)

    cabecalho = valores[0] if valores[0] else colunas_padrao
    linhas = valores[1:]
    if not linhas:
        return pd.DataFrame(columns=cabecalho)
    return pd.DataFrame(linhas, columns=cabecalho)


def carregar_dados(gc: gspread.Client) -> dict:
    """Lê as 3 abas centrais da planilha principal e devolve DataFrames tipados."""
    planilha = gc.open_by_key(PLANILHA_PRINCIPAL_ID)

    df_usinas_cnpj = _ler_aba(planilha, "dim_usinas_cnpj")
    df_cliente_mensal = _ler_aba(planilha, "fato_cliente_mensal")
    df_saldo_atual = _ler_aba(planilha, "fato_saldo_atual")
    df_leads_atual = _ler_aba(planilha, "fato_leads_atual")

    for col in ["energia_consumida_kwh", "energia_injetada_kwh", "energia_faturada_kwh",
                "kwh_compensado", "credito_kwh"]:
        if col in df_cliente_mensal.columns:
            df_cliente_mensal[col] = _num(df_cliente_mensal[col])

    for col in ["percentual_compensacao", "saldo_credito_acumulado"]:
        if col in df_saldo_atual.columns:
            df_saldo_atual[col] = _num(df_saldo_atual[col])

    if "consumo_compensavel_blue" in df_leads_atual.columns:
        df_leads_atual["consumo_compensavel_blue"] = _num(df_leads_atual["consumo_compensavel_blue"])

    return {
        "usinas_cnpj": df_usinas_cnpj,
        "cliente_mensal": df_cliente_mensal,
        "saldo_atual": df_saldo_atual,
        "leads_atual": df_leads_atual,
    }


# ==========================================
# INDICADORES POR CLIENTE
# ==========================================

def meses_autonomia_cliente(saldo: float, consumo_medio: float) -> float:
    """meses de autonomia = saldo / consumo médio mensal do cliente."""
    return round(saldo / consumo_medio, 2) if consumo_medio else 0.0


def status_autonomia(meses: float) -> str:
    if meses < LIMIAR_MESES_CRITICO:
        return "crítico"
    if meses < LIMIAR_MESES_MINIMO:
        return "abaixo do alvo"
    if meses > LIMIAR_MESES_MAXIMO:
        return "excedente"
    return "ok"


def _ultimos_n_meses(df_usina: pd.DataFrame, n: int = 3) -> list:
    return sorted(df_usina["mes_referencia"].unique())[-n:]


def _normalizar_codigo(v) -> str:
    return str(v).strip().replace(" ", "").replace(".", "")


def _resolver_ug(df_usinas_cnpj: pd.DataFrame, usina: str) -> str:
    """Resolve o código da UG (geradora) de uma usina, a partir de dim_usinas_cnpj."""
    if df_usinas_cnpj.empty or "usina" not in df_usinas_cnpj.columns or "ug" not in df_usinas_cnpj.columns:
        return ""
    match = df_usinas_cnpj[df_usinas_cnpj["usina"].str.strip().str.lower() == usina.strip().lower()]
    if match.empty:
        return ""
    return _normalizar_codigo(match["ug"].iloc[0])


def indicadores_clientes(df_cliente_mensal: pd.DataFrame, df_saldo_atual: pd.DataFrame,
                          usina: str, n_meses: int = 3) -> pd.DataFrame:
    """Retorna um DataFrame com consumo médio, saldo e meses de autonomia por cliente da usina."""
    df_u = df_cliente_mensal[df_cliente_mensal["usina"] == usina]
    if df_u.empty:
        return pd.DataFrame(columns=["codigo_cliente", "consumo_medio", "qtd_meses",
                                      "saldo", "meses_autonomia", "status"])

    meses = _ultimos_n_meses(df_u, n_meses)
    df_janela = df_u[df_u["mes_referencia"].isin(meses)]

    consumo = (
        df_janela.groupby("codigo_cliente")["energia_consumida_kwh"]
        .agg(consumo_medio="mean", qtd_meses="count")
        .reset_index()
    )

    saldo_u = df_saldo_atual[df_saldo_atual["usina"] == usina][["codigo_cliente", "saldo_credito_acumulado"]]
    saldo_u = saldo_u.rename(columns={"saldo_credito_acumulado": "saldo"})

    df_out = consumo.merge(saldo_u, on="codigo_cliente", how="left")
    df_out["saldo"] = df_out["saldo"].fillna(0.0)
    df_out["meses_autonomia"] = df_out.apply(
        lambda r: meses_autonomia_cliente(r["saldo"], r["consumo_medio"]), axis=1
    )
    df_out["status"] = df_out["meses_autonomia"].apply(status_autonomia)
    return df_out.sort_values("meses_autonomia").reset_index(drop=True)


# ==========================================
# INDICADORES POR USINA
# ==========================================

def indicadores_usina(df_cliente_mensal: pd.DataFrame, df_saldo_atual: pd.DataFrame,
                       df_usinas_cnpj: pd.DataFrame, df_leads_atual: pd.DataFrame,
                       usina: str, n_meses: int = 3) -> dict:
    """
    capacidade = média de injeção (geração) da usina nos últimos N meses.

    ocupação = soma do consumo_3m de TODAS as unidades presentes na Gestão de Leads da usina
               (fonte da verdade de quem pertence à usina, não só quem aparece no histórico de
               faturamento). Quando uma unidade não tem consumo_3m no ledger central, usa o
               consumo contratado ("Consumo compensável Blue") como aproximação.
    compensando = mesma soma, mas só das unidades com status "Compensando" ou "Primeiro Faturamento".
    aguardando_compensacao / aguardando_rateio = soma do consumo CONTRATADO das unidades com
               esses status (ainda não têm consumo_3m real, por definição).

    saldo_beneficiarias = saldo acumulado de todos os clientes EXCETO a própria UG geradora
                          (é esse saldo que define os "meses de crédito na usina", seguindo a
                          mesma metodologia já usada na análise gerencial manual da NCA).
    saldo_geradora = saldo acumulado que ficou na própria UG (reportado à parte, não conta para a meta de 3 meses).
    """
    df_u = df_cliente_mensal[df_cliente_mensal["usina"] == usina]
    meses = _ultimos_n_meses(df_u, n_meses) if not df_u.empty else []
    df_janela = df_u[df_u["mes_referencia"].isin(meses)] if meses else df_u.iloc[0:0]

    capacidade = float(df_janela.groupby("mes_referencia")["energia_injetada_kwh"].sum().mean()) \
        if not df_janela.empty else 0.0

    consumo_3m_lookup = {}
    if not df_janela.empty:
        consumo_3m_lookup = {
            _normalizar_codigo(k): v
            for k, v in df_janela.groupby("codigo_cliente")["energia_consumida_kwh"].mean().items()
        }

    df_leads_usina = (
        df_leads_atual[df_leads_atual["usina"] == usina]
        if not df_leads_atual.empty and "usina" in df_leads_atual.columns
        else df_leads_atual.iloc[0:0]
    )

    ocupacao = compensando = aguardando_compensacao = aguardando_rateio = 0.0
    for _, row in df_leads_usina.iterrows():
        codigo_norm = _normalizar_codigo(row.get("codigo_cliente", ""))
        contratado = float(row.get("consumo_compensavel_blue", 0) or 0)
        consumo_3m = consumo_3m_lookup.get(codigo_norm, contratado)
        status = str(row.get("status", "")).strip().lower()

        ocupacao += consumo_3m
        if status in STATUS_COMPENSANDO:
            compensando += consumo_3m
        elif status == STATUS_AGUARDANDO_COMPENSACAO:
            aguardando_compensacao += contratado
        elif status == STATUS_AGUARDANDO_RATEIO:
            aguardando_rateio += contratado

    percentual_ocupado = round((ocupacao / capacidade * 100), 2) if capacidade else 0.0

    df_saldo_usina = df_saldo_atual[df_saldo_atual["usina"] == usina].copy()
    ug_codigo = _resolver_ug(df_usinas_cnpj, usina)
    if ug_codigo and not df_saldo_usina.empty:
        df_saldo_usina["_codigo_norm"] = df_saldo_usina["codigo_cliente"].apply(_normalizar_codigo)
        saldo_beneficiarias = float(
            df_saldo_usina.loc[df_saldo_usina["_codigo_norm"] != ug_codigo, "saldo_credito_acumulado"].sum()
        )
        saldo_geradora = float(
            df_saldo_usina.loc[df_saldo_usina["_codigo_norm"] == ug_codigo, "saldo_credito_acumulado"].sum()
        )
    else:
        # Sem UG resolvida (usina fora de dim_usinas_cnpj): considera todo o saldo como beneficiárias.
        saldo_beneficiarias = float(df_saldo_usina["saldo_credito_acumulado"].sum())
        saldo_geradora = 0.0

    meses_autonomia_usina = round(saldo_beneficiarias / ocupacao, 2) if ocupacao else 0.0

    return {
        "usina": usina,
        "capacidade": round(capacidade, 2),
        "ocupacao": round(ocupacao, 2),
        "percentual_ocupado": percentual_ocupado,
        "saldo_beneficiarias": round(saldo_beneficiarias, 2),
        "saldo_geradora": round(saldo_geradora, 2),
        "meses_autonomia_usina": meses_autonomia_usina,
        "compensando": round(compensando, 2),
        "aguardando_compensacao": round(aguardando_compensacao, 2),
        "aguardando_rateio": round(aguardando_rateio, 2),
        "n_meses_considerados": len(meses),
    }


def classificar_caso(percentual_ocupado: float, meses_autonomia_usina: float) -> dict:
    """
    Classifica a usina na matriz de 9 casos das diretrizes:
    ocupação (<100% / =100% / >100%) x saldo (<2 / 2-4 / >4 meses).
    """
    if percentual_ocupado > 100.5:
        ocup_status, ocup_label = "acima", "Ocupação > 100%"
    elif percentual_ocupado < 99.5:
        ocup_status, ocup_label = "abaixo", "Ocupação < 100%"
    else:
        ocup_status, ocup_label = "no_limite", "Ocupação = 100%"

    if meses_autonomia_usina > LIMIAR_MESES_MAXIMO:
        saldo_status, saldo_label = "acima", "Saldo > 4 meses"
    elif meses_autonomia_usina < LIMIAR_MESES_MINIMO:
        saldo_status, saldo_label = "abaixo", "Saldo < 2 meses"
    else:
        saldo_status, saldo_label = "alvo", "Saldo entre 2 e 4 meses"

    casos = {
        ("no_limite", "alvo"): "a",
        ("no_limite", "acima"): "b",
        ("no_limite", "abaixo"): "c",
        ("acima", "alvo"): "d",
        ("acima", "acima"): "e",
        ("acima", "abaixo"): "f",
        ("abaixo", "alvo"): "g",
        ("abaixo", "acima"): "h",
        ("abaixo", "abaixo"): "i",
    }
    caso = casos[(ocup_status, saldo_status)]

    return {
        "caso": caso,
        "descricao": f"{ocup_label} · {saldo_label}",
        "ocupacao_status": ocup_status,
        "saldo_status": saldo_status,
    }


# ==========================================
# INDICADORES POR CNPJ
# ==========================================

def indicadores_cnpj(df_usinas_cnpj: pd.DataFrame, df_cliente_mensal: pd.DataFrame,
                      df_saldo_atual: pd.DataFrame, df_leads_atual: pd.DataFrame,
                      cnpj: str, n_meses: int = 3) -> dict:
    """Consolida os indicadores de todas as usinas de um CNPJ."""
    usinas = df_usinas_cnpj[df_usinas_cnpj["cnpj"] == cnpj]["usina"].tolist()

    ind_por_usina = [
        indicadores_usina(df_cliente_mensal, df_saldo_atual, df_usinas_cnpj, df_leads_atual, u, n_meses)
        for u in usinas
    ]

    capacidade_total = sum(i["capacidade"] for i in ind_por_usina)
    ocupacao_total = sum(i["ocupacao"] for i in ind_por_usina)
    saldo_total = sum(i["saldo_beneficiarias"] for i in ind_por_usina)
    percentual_ocupado = round((ocupacao_total / capacidade_total * 100), 2) if capacidade_total else 0.0
    meses_autonomia = round(saldo_total / ocupacao_total, 2) if ocupacao_total else 0.0

    return {
        "cnpj": cnpj,
        "qtd_usinas": len(usinas),
        "capacidade": round(capacidade_total, 2),
        "ocupacao": round(ocupacao_total, 2),
        "percentual_ocupado": percentual_ocupado,
        "saldo": round(saldo_total, 2),
        "meses_autonomia": meses_autonomia,
        "compensando": round(sum(i["compensando"] for i in ind_por_usina), 2),
        "aguardando_compensacao": round(sum(i["aguardando_compensacao"] for i in ind_por_usina), 2),
        "aguardando_rateio": round(sum(i["aguardando_rateio"] for i in ind_por_usina), 2),
        "usinas": ind_por_usina,
    }


# ==========================================
# SUGESTÕES DE APOIO ENTRE USINAS DO MESMO CNPJ
# ==========================================

def sugestoes_apoio(df_usinas_cnpj: pd.DataFrame, df_cliente_mensal: pd.DataFrame,
                     df_saldo_atual: pd.DataFrame, df_leads_atual: pd.DataFrame,
                     cnpj: str, n_meses: int = 3) -> dict:
    """
    Identifica usinas 'doadoras' (>4 meses de autonomia, com folga de ocupação)
    e clientes 'críticos' (<2 meses, priorizando <1) nas usinas do mesmo CNPJ,
    e propõe uma distribuição proporcional ao déficit de cada cliente crítico.

    É uma sugestão para avaliação manual — não altera nenhum rateio automaticamente,
    já que mudanças reais na concessionária continuam sendo feitas à mão.
    """
    usinas = df_usinas_cnpj[df_usinas_cnpj["cnpj"] == cnpj]["usina"].tolist()

    doadoras = []
    criticos = []

    for usina in usinas:
        ind = indicadores_usina(df_cliente_mensal, df_saldo_atual, df_usinas_cnpj, df_leads_atual, usina, n_meses)
        if ind["meses_autonomia_usina"] > LIMIAR_MESES_MAXIMO:
            folga_percentual = max(0.0, 100.0 - ind["percentual_ocupado"])
            capacidade_livre_kwh = round(ind["capacidade"] * folga_percentual / 100, 2)
            doadoras.append({
                "usina": usina,
                "meses_autonomia_usina": ind["meses_autonomia_usina"],
                "percentual_ocupado": ind["percentual_ocupado"],
                "capacidade_livre_kwh": capacidade_livre_kwh,
            })

        df_clientes = indicadores_clientes(df_cliente_mensal, df_saldo_atual, usina, n_meses)
        criticos_usina = df_clientes[df_clientes["meses_autonomia"] < LIMIAR_MESES_MINIMO].copy()
        criticos_usina["usina"] = usina
        criticos_usina["deficit_kwh"] = (
            LIMIAR_MESES_ALVO * criticos_usina["consumo_medio"] - criticos_usina["saldo"]
        ).clip(lower=0)
        criticos.append(criticos_usina)

    df_criticos = pd.concat(criticos, ignore_index=True) if criticos else pd.DataFrame()
    if not df_criticos.empty:
        df_criticos = df_criticos.sort_values("meses_autonomia").reset_index(drop=True)

    capacidade_livre_total = sum(d["capacidade_livre_kwh"] for d in doadoras)
    deficit_total = float(df_criticos["deficit_kwh"].sum()) if not df_criticos.empty else 0.0

    propostas = []
    if capacidade_livre_total > 0 and deficit_total > 0:
        for _, cliente in df_criticos.iterrows():
            proporcao = cliente["deficit_kwh"] / deficit_total
            kwh_sugerido = round(min(cliente["deficit_kwh"], proporcao * capacidade_livre_total), 2)
            propostas.append({
                "usina_necessitada": cliente["usina"],
                "codigo_cliente": cliente["codigo_cliente"],
                "meses_autonomia": cliente["meses_autonomia"],
                "deficit_kwh": round(cliente["deficit_kwh"], 2),
                "kwh_sugerido_mes": kwh_sugerido,
            })

    return {
        "cnpj": cnpj,
        "usinas_doadoras": doadoras,
        "capacidade_livre_total_kwh": round(capacidade_livre_total, 2),
        "clientes_criticos": df_criticos,
        "propostas_redistribuicao": propostas,
    }


# ==========================================
# PLANILHA GERENCIAL (formato "Geral" + "Usinas", no molde da análise manual)
# ==========================================

def calcular_rateio_clientes(df_cliente_mensal: pd.DataFrame, df_saldo_atual: pd.DataFrame,
                              df_usinas_cnpj: pd.DataFrame, df_leads_atual: pd.DataFrame,
                              usina: str, n_meses: int = 3) -> pd.DataFrame:
    """
    Estende indicadores_clientes com as colunas de rateio (mesma lógica de
    processador._enriquecer_gestao_leads, só que a partir do histórico acumulado
    nas abas centrais em vez de um único relatório):
      - Rateio Mensal Estável = consumo médio / capacidade da usina
      - Rateio Corretivo: cliente <2 meses -> cobre o déficit; 2-4 meses -> mantém
        proporcional ao consumo; >4 meses -> zera (tem excedente de crédito)
      - Rateio Normalizado: Rateio Corretivo renormalizado para somar 100% na usina
      - Rateio Sugerido: hoje igual ao Normalizado (proposta automática — o ajuste
        fino/manual final continua sendo decisão da equipe)
      - Meses de Crédito Após Rateio: simulação de meses de autonomia se o Rateio
        Sugerido for aplicado
    'Último Rateio Válido' e 'Meses de Crédito Mantendo Rateio' ficam zerados por
    enquanto — dependem de um input do rateio realmente vigente na Coelba, que
    ainda não existe no pipeline.
    """
    ind_usina = indicadores_usina(df_cliente_mensal, df_saldo_atual, df_usinas_cnpj, df_leads_atual, usina, n_meses)
    capacidade = ind_usina["capacidade"]

    df = indicadores_clientes(df_cliente_mensal, df_saldo_atual, usina, n_meses)
    if df.empty:
        for col in ["rateio_mensal_estavel", "rateio_corretivo", "rateio_normalizado",
                    "rateio_sugerido", "meses_apos_rateio", "ultimo_rateio_valido", "meses_mantendo_rateio"]:
            df[col] = []
        return df

    df["rateio_mensal_estavel"] = df["consumo_medio"].apply(
        lambda c: round(c / capacidade, 4) if capacidade else 0.0
    )

    def _corretivo(row):
        if not capacidade:
            return 0.0
        m, c, s = row["meses_autonomia"], row["consumo_medio"], row["saldo"]
        if m < LIMIAR_MESES_MINIMO:
            return round((c * 4 - s) / capacidade, 4)
        elif m < LIMIAR_MESES_MAXIMO:
            return round(c / capacidade, 4)
        else:
            return 0.0
    df["rateio_corretivo"] = df.apply(_corretivo, axis=1)

    soma = df["rateio_corretivo"].sum()
    df["rateio_normalizado"] = df["rateio_corretivo"].apply(lambda x: round(x / soma, 4) if soma else 0.0)
    df["rateio_sugerido"] = df["rateio_normalizado"]

    def _meses_apos(row):
        c, s, rn = row["consumo_medio"], row["saldo"], row["rateio_sugerido"]
        return round(((rn * capacidade) - c + s) / c, 2) if c else 0.0
    df["meses_apos_rateio"] = df.apply(_meses_apos, axis=1)

    df["ultimo_rateio_valido"] = 0.0
    df["meses_mantendo_rateio"] = df.apply(
        lambda r: round(((r["ultimo_rateio_valido"] * capacidade) - r["consumo_medio"] + r["saldo"]) / r["consumo_medio"], 2)
        if r["consumo_medio"] else 0.0, axis=1
    )
    return df


def montar_aba_usinas(df_usinas_cnpj: pd.DataFrame, df_cliente_mensal: pd.DataFrame,
                       df_saldo_atual: pd.DataFrame, df_leads_atual: pd.DataFrame,
                       cnpj: str, n_meses: int = 3) -> pd.DataFrame:
    """Monta a tabela por cliente (todas as usinas do CNPJ empilhadas), no molde da aba 'Usinas' manual."""
    usinas = df_usinas_cnpj[df_usinas_cnpj["cnpj"] == cnpj]["usina"].tolist()
    sugestoes = sugestoes_apoio(df_usinas_cnpj, df_cliente_mensal, df_saldo_atual, df_leads_atual, cnpj, n_meses)
    nomes_doadoras = ", ".join(d["usina"] for d in sugestoes["usinas_doadoras"])

    propostas_por_cliente = {
        (p["usina_necessitada"], str(p["codigo_cliente"])): p["kwh_sugerido_mes"]
        for p in sugestoes["propostas_redistribuicao"]
    }

    blocos = []
    for usina in usinas:
        df_u = calcular_rateio_clientes(df_cliente_mensal, df_saldo_atual, df_usinas_cnpj, df_leads_atual, usina, n_meses)
        if df_u.empty:
            continue
        df_u.insert(0, "usina", usina)
        df_u["apoio_recebido_kwh"] = df_u.apply(
            lambda r: propostas_por_cliente.get((r["usina"], str(r["codigo_cliente"])), 0.0), axis=1
        )
        df_u["apoio_fonte"] = df_u["apoio_recebido_kwh"].apply(lambda v: nomes_doadoras if v else "")
        blocos.append(df_u)

    if not blocos:
        return pd.DataFrame()
    return pd.concat(blocos, ignore_index=True)


def montar_aba_geral(df_usinas_cnpj: pd.DataFrame, df_cliente_mensal: pd.DataFrame,
                      df_saldo_atual: pd.DataFrame, df_leads_atual: pd.DataFrame,
                      cnpj: str, n_meses: int = 3) -> pd.DataFrame:
    """Monta a tabela wide (indicadores nas linhas, usinas nas colunas), no molde da aba 'Geral' manual."""
    ind_cnpj = indicadores_cnpj(df_usinas_cnpj, df_cliente_mensal, df_saldo_atual, df_leads_atual, cnpj, n_meses)

    colunas = {}
    for ind_u in ind_cnpj["usinas"]:
        caso = classificar_caso(ind_u["percentual_ocupado"], ind_u["meses_autonomia_usina"])
        colunas[ind_u["usina"]] = [
            ind_u["capacidade"],
            ind_u["ocupacao"],
            ind_u["percentual_ocupado"],
            ind_u["saldo_beneficiarias"],
            ind_u["saldo_geradora"],
            ind_u["meses_autonomia_usina"],
            ind_u["compensando"],
            ind_u["aguardando_compensacao"],
            ind_u["aguardando_rateio"],
            f"{caso['caso'].upper()} — {caso['descricao']}",
        ]

    caso_consolidado = classificar_caso(ind_cnpj["percentual_ocupado"], ind_cnpj["meses_autonomia"])
    colunas[f"{cnpj} Consolidado"] = [
        ind_cnpj["capacidade"],
        ind_cnpj["ocupacao"],
        ind_cnpj["percentual_ocupado"],
        ind_cnpj["saldo"],
        sum(u["saldo_geradora"] for u in ind_cnpj["usinas"]),
        ind_cnpj["meses_autonomia"],
        ind_cnpj["compensando"],
        ind_cnpj["aguardando_compensacao"],
        ind_cnpj["aguardando_rateio"],
        f"{caso_consolidado['caso'].upper()} — {caso_consolidado['descricao']}",
    ]

    indices = [
        "Geração Média (kWh)", "Ocupação (kWh)", "Percentual Ocupado (%)",
        "Saldo Beneficiárias (kWh)", "Saldo na Unidade Geradora (kWh)",
        "Meses de Crédito na Usina", "Compensando (kWh)",
        "Aguardando Compensação (kWh)", "Aguardando Rateio (kWh)", "Caso (matriz 9 casos)",
    ]
    return pd.DataFrame(colunas, index=indices)


def gerar_planilha_gerencial(gc: gspread.Client, df_usinas_cnpj: pd.DataFrame, df_cliente_mensal: pd.DataFrame,
                              df_saldo_atual: pd.DataFrame, df_leads_atual: pd.DataFrame, cnpj: str, n_meses: int = 3,
                              drive_folder_id: str = None) -> tuple:
    """
    Cria (ou recria) a planilha 'Gerencial_{cnpj}' no Drive, com as abas 'Geral' e
    'Usinas', no mesmo molde da análise gerencial manual (ex.: Análise_Gerencial_NCA.xlsx).
    Retorna (nome_planilha, url).
    """
    nome_planilha = f"Gerencial_{cnpj}"

    try:
        antiga = gc.open(nome_planilha)
        gc.del_spreadsheet(antiga.id)
    except gspread.exceptions.SpreadsheetNotFound:
        pass

    planilha = gc.create(nome_planilha, folder_id=drive_folder_id) if drive_folder_id else gc.create(nome_planilha)

    df_geral = montar_aba_geral(df_usinas_cnpj, df_cliente_mensal, df_saldo_atual, df_leads_atual, cnpj, n_meses)
    ws_geral = planilha.add_worksheet(title="Geral", rows=str(len(df_geral) + 10), cols=str(len(df_geral.columns) + 3))
    ws_geral.update([[""] + df_geral.columns.tolist()] + [[idx] + row.tolist() for idx, row in df_geral.iterrows()])

    df_usinas_tab = montar_aba_usinas(df_usinas_cnpj, df_cliente_mensal, df_saldo_atual, df_leads_atual, cnpj, n_meses)
    ws_usinas = planilha.add_worksheet(
        title="Usinas", rows=str(len(df_usinas_tab) + 10), cols=str(len(df_usinas_tab.columns) + 3)
    )
    if not df_usinas_tab.empty:
        ws_usinas.update([df_usinas_tab.columns.tolist()] + df_usinas_tab.values.tolist())

    try:
        planilha.del_worksheet(planilha.worksheet("Sheet1"))
    except gspread.exceptions.WorksheetNotFound:
        pass

    url = f"https://docs.google.com/spreadsheets/d/{planilha.id}"
    return nome_planilha, url
