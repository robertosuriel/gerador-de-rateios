"""
app_rateio.py
Streamlit — Gerador de Planilha de Rateio & Saúde das Usinas

Fluxo completo:
  1. Upload do relatório Coelba (PDF)
  2. Extração dos dados pelo Gemini
  3. Leitura da dim_relacao_ugs da planilha principal
  4. Download e filtro da Gestão de Leads (SharePoint)
  5. Criação da planilha rateio_{id_relatorio} no Google Drive
  6. Gravação de todas as abas
"""

import json
import sys
import math
import time
import threading
import traceback

import fitz  # PyMuPDF
import gspread
import pandas as pd
import streamlit as st
import google.generativeai as genai
from google.api_core.retry import Retry as _GoogleRetry
from streamlit.runtime.scriptrunner import add_script_run_ctx, get_script_run_ctx

from config import GEMINI_API_KEY, GOOGLE_SHEETS_CREDENTIALS
import gestao_creditos
import registro_relatorios
# Supondo que você tenha este módulo local no seu projeto
from processador import executar_pipeline

# ==========================================
# CONFIGURAÇÕES E PROMPT
# ==========================================
PROMPT_BASE = """
Analise os dados do relatório de faturamento de microgeração de energia (Neoenergia Coelba) e extraia as informações formatando-as EXCLUSIVAMENTE em um objeto JSON válido, sem textos adicionais, markdown ou explicações. 

O JSON deve conter 6 chaves principais: dim_relacao_ugs, fato_info_relatorio, fato_historico_3m, agg_resumo_3m, fato_resumo_saldo, fato_historico_13m.

USE EXATAMENTE estes nomes de chave (snake_case) em cada objeto — não invente nomes alternativos nem troque a unidade/sufixo:
1. dim_relacao_ugs: id, ug, usina
2. fato_info_relatorio (um único objeto, não uma lista): id_relatorio, cliente, ug, periodo_inicial, periodo_final, periodo_final_completo
   - ATENÇÃO AO CÓDIGO DA UG (CRÍTICO, erro comum): o campo 'ug' é o número que aparece IMEDIATAMENTE APÓS o nome do cliente na linha "Cliente:" do cabeçalho do relatório (ex.: "Cliente: BLUE SOLUTIONS LTDA 7086422110" → ug = "7086422110"). Esse mesmo número também aparece como um dos "CÓDIGO DO CLIENTE" na tabela "RESUMO DO SALDO DE CRÉDITO POR UNIDADE" (normalmente a linha da unidade geradora, com maior energia injetada). NÃO confunda com os números da coluna "Instalação" das tabelas mensais de "Injetado"/"Consumo" — esses são identificadores de medidor/instalação, DIFERENTES do código da UG, mesmo quando têm formato parecido.
3. fato_historico_3m: id_relatorio, mes_referencia, codigo_cliente, energia_consumida_kwh, energia_injetada_kwh, energia_faturada_kwh, kwh_compensado, credito_kwh
4. agg_resumo_3m: id_relatorio, codigo_cliente, media_consumo_3m_kwh, media_injecao_3m_kwh, qtd_registros
5. fato_resumo_saldo: id_relatorio, codigo_cliente, percentual_compensacao, saldo_credito_acumulado
6. fato_historico_13m: mes_referencia, codigo_cliente, energia_consumida_kwh, energia_injetada_kwh, energia_faturada_kwh, kwh_compensado, credito_kwh

Para garantir precisão, localize as informações com base na seguinte ESTRUTURA DO RELATÓRIO:
1. Cabeçalho (Início): Contém os dados do Cliente, a UG principal (Contrato/Instalação) e o Período. Use essas informações para preencher 'dim_relacao_ugs' e 'fato_info_relatorio'.
2. Detalhamento Mensal: Descreve o comportamento de injeção e consumo mês a mês.
3. Seção "DADOS DOS ÚLTIMOS 13 MESES":
   - REGRA DA JANELA DE REFERÊNCIA (CRÍTICO): O objetivo é focar apenas nos clientes atualmente ativos. Para isso:
     * Passo A: Identifique o mês da ÚLTIMA linha desta tabela (ex: jun/2026).
     * Passo B: Avalie se este último mês está "incompleto" (ex: tem apenas 1 ou 2 registros, como a UG principal, enquanto o mês imediatamente anterior tem vários registros de beneficiárias).
     * Passo C: Se estiver incompleto, descarte este último mês. A sua "Janela de Referência" serão os 3 meses completos imediatamente anteriores (ex: se jun/2026 está incompleto, a janela é mar/2026, abr/2026 e mai/2026). Se o último mês estiver completo, a janela inclui ele e os 2 anteriores.
   - EXTRAÇÃO PARA fato_historico_3m: Extraia APENAS as linhas da tabela cujo mês de referência pertença EXATAMENTE aos 3 meses da Janela de Referência definida no Passo C. Ignore qualquer registro fora desta janela.
   - CÁLCULO PARA agg_resumo_3m: Calcule a média de consumo e injeção para cada código de cliente com base nas linhas extraídas. ATENÇÃO MATEMÁTICA: Ausência de dados NÃO é zero. Para calcular a média, divida a soma dos valores EXATAMENTE pelo número de meses em que aquele cliente possui registro dentro da janela. Este divisor deve ser o mesmo valor preenchido na chave 'qtd_registros' (Se encontrou 2 meses na janela, divida por 2; se encontrou 1 mês, a média é igual ao próprio mês).
   - EXTRAÇÃO PARA fato_historico_13m: Diferente de fato_historico_3m, aqui extraia TODAS as linhas da tabela "DADOS DOS ÚLTIMOS 13 MESES", sem nenhuma janela ou filtro — todos os meses e todos os códigos de cliente presentes. Cada linha deve virar um objeto com as chaves: mes_referencia (converta o mês por extenso, ex. "abr/2025", para o formato numérico AAAAMM, ex. "202504"), codigo_cliente, energia_consumida_kwh, energia_injetada_kwh, energia_faturada_kwh, kwh_compensado (coluna "KWh Compensado"), credito_kwh (coluna "CRÉDITO").
4. Seção "RESUMO DO SALDO DE CRÉDITO POR UNIDADE": Tabela localizada perto do fim do documento. Extraia os dados de 'fato_resumo_saldo' exclusivamente daqui.

REGRAS ESTRITAS DE SINTAXE JSON:
- Não utilize índices numéricos dentro de arrays (Incorreto: `[0: {...}, 1: {...}]`. Correto: `[ {...}, {...} ]`).
- Garanta que TODAS as propriedades de um objeto estejam separadas por vírgula (Ex: `"chave1": "valor1", "chave2": "valor2"`).
- Certifique-se de usar aspas duplas em todas as chaves (keys) e valores de texto (strings).
- Trate valores nulos ou vazios numéricos como 0. Transforme vírgulas em pontos para decimais.

Formato do id_relatorio: Concatenação de {ug}_{ano_mes_inicial}_{ano_mes_final_completo} (Ex: 7084200845_202506_202606). Transforme meses por extenso em formato numérico (AAAAMM).
"""

# ==========================================
# CONFIGURAÇÃO DA PÁGINA E BANCO DE DADOS TEMPORÁRIO
# ==========================================
st.set_page_config(
    page_title="Gerador de Rateio — BlueSolutions",
    page_icon="📊",
    layout="wide",
)

# Estado da navegação da aba "Saúde das Usinas"
if 'cnpj_selecionado' not in st.session_state:
    st.session_state.cnpj_selecionado = None

# ==========================================
# CSS PERSONALIZADO
# ==========================================
st.markdown("""
<style>
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #FF3366 0%, #FACC15 100%);
        color: white;
    }
    [data-testid="stSidebar"] * { color: white !important; }
    
    div.stButton > button[kind="primary"] {
        background-color: #FF3366;
        color: white;
        border: none;
        border-radius: 8px;
        font-weight: 700;
        padding: 0.75rem 1.5rem;
        transition: all 0.3s ease;
    }
    div.stButton > button[kind="primary"]:hover {
        background-color: #E62E5C;
        transform: translateY(-2px);
    }

    .main-header {
        background: linear-gradient(to right, #ffffff, #f8f9fa);
        padding: 25px 30px;
        border-radius: 15px;
        border-left: 8px solid #FF3366;
        box-shadow: 0 6px 15px rgba(0,0,0,0.05);
        margin-bottom: 30px;
        display: flex;
        align-items: center;
    }
    .main-header h1 {
        color: #31333F;
        margin: 0;
        font-size: 2.0rem;
        font-weight: 800;
    }
    
    /* ESTILOS PARA OS CARDS GERENCIAIS */
    .card-gerencial {
        background: white;
        border: 2px solid #e0e0e0;
        border-radius: 10px;
        padding: 20px;
        box-shadow: 0 4px 6px rgba(0,0,0,0.05);
        margin-bottom: 10px;
        border-top: 5px solid #FF3366;
    }
    .card-gerencial h3 {
        margin-top: 0;
        color: #31333F;
        border-bottom: 1px solid #eee;
        padding-bottom: 10px;
        font-weight: bold;
    }
    .metric-row {
        display: flex;
        justify-content: space-between;
        margin-bottom: 5px;
        font-size: 0.95rem;
        color: #555;
    }
    .metric-row strong { color: #222; }
</style>
""", unsafe_allow_html=True)

# ==========================================
# LOG EM TEMPO REAL E FUNÇÕES GEMINI
# ==========================================
class StreamlitRedirect:
    def __init__(self, placeholder):
        self.placeholder = placeholder
        self.text = ""
        self.ctx = get_script_run_ctx()

    def write(self, s):
        if not s: return
        self.text += s
        linhas = self.text.split("\n")[-20:]
        try:
            if self.ctx: add_script_run_ctx(threading.current_thread(), self.ctx)
            self.placeholder.code("\n".join(linhas), language="bash")
        except Exception: pass
    def flush(self): pass

def extrair_texto_pdf(pdf_bytes: bytes) -> str:
    texto = ""
    with fitz.open(stream=pdf_bytes, filetype="pdf") as pdf:
        for pagina in pdf: texto += pagina.get_text("text") + "\n"
    return texto

def chamar_gemini(texto_pdf: str) -> dict:
    genai.configure(api_key=GEMINI_API_KEY)
    model = genai.GenerativeModel("gemini-3.5-flash")
    prompt = PROMPT_BASE + "\n" + texto_pdf
    _no_retry = _GoogleRetry(predicate=lambda _: False, deadline=180.0)
    resposta = model.generate_content(prompt, request_options={"retry": _no_retry})
    texto = (resposta.text or "").strip()
    
    if texto.startswith("```json"): 
        texto = texto[7:-3].strip()
    elif texto.startswith("```"): 
        texto = texto[3:-3].strip()
        
    try:
        return json.loads(texto)
    except json.JSONDecodeError as e:
        trecho = texto[:500].replace("\n", " ")
        raise RuntimeError(f"Resposta do Gemini não veio em JSON válido. Trecho: {trecho}") from e

def chamar_gemini_com_progresso(texto_pdf: str, barra_gemini, ctx) -> dict:
    n_chars = len(texto_pdf)
    tempo_estimado = max(30.0, min(180.0, n_chars / 300))
    resultado, erro = [None], [None]

    def _run():
        try: resultado[0] = chamar_gemini(texto_pdf)
        except Exception as e: erro[0] = e

    t = threading.Thread(target=_run, daemon=True)
    add_script_run_ctx(t, ctx)
    t.start()

    inicio = time.time()
    while t.is_alive():
        elapsed = time.time() - inicio
        pct = min(0.90, 1.0 - math.exp(-2.5 * elapsed / tempo_estimado))
        barra_gemini.progress(pct, text=f"⏳ Processando... {int(elapsed)}s")
        time.sleep(0.4)

    t.join()
    if erro[0]: raise erro[0]
    barra_gemini.progress(1.0, text=f"✅ Concluído em {int(time.time() - inicio)}s")
    return resultado[0]

# ==========================================
# SIDEBAR E TABS
# ==========================================
st.sidebar.markdown("## 📊 Menu")
st.sidebar.markdown("---")
mostrar_json = st.sidebar.checkbox("Mostrar JSON extraído (Aba Rateio)", value=False)

tab_rateio, tab_saude, tab_relatorios = st.tabs(
    ["📑 Gerador de Rateio", "🏭 Saúde das Usinas", "📋 Relatórios Carregados"]
)

# ------------------------------------------
# ABA 1: GERADOR DE RATEIO
# ------------------------------------------
with tab_rateio:
    st.markdown("""
    <div class="main-header">
        <span class="header-icon">📊</span>
        <div>
            <h1>Gerador de Planilha de Rateio</h1>
            <p>Upload do relatório Coelba → Gemini extrai → planilha completa criada no Drive.</p>
        </div>
    </div>
    """, unsafe_allow_html=True)

    arquivos = st.file_uploader("📂 Selecione um ou mais relatórios Coelba (PDF)", type=["pdf"], accept_multiple_files=True)
    forcar_duplicado = st.checkbox("Processar mesmo se o arquivo já tiver sido carregado antes", value=False)

    if arquivos:
        if st.button("▶️ Gerar Planilha de Rateio", type="primary", use_container_width=True):
            barra = st.progress(0, text="Iniciando...")
            log_placeholder = st.empty()
            resultados = {}
            old_stdout = sys.stdout
            sys.stdout = StreamlitRedirect(log_placeholder)

            try:
                total = len(arquivos)
                for i, arquivo in enumerate(arquivos):
                    barra.progress(i / total, text=f"Processando {arquivo.name}...")
                    try:
                        pdf_bytes = arquivo.read()

                        hash_pdf = registro_relatorios.calcular_hash(pdf_bytes)
                        gc_check = gspread.service_account(filename=GOOGLE_SHEETS_CREDENTIALS)
                        duplicado = registro_relatorios.verificar_duplicado(gc_check, hash_pdf)
                        if duplicado and not forcar_duplicado:
                            resultados[arquivo.name] = ("duplicado", duplicado)
                            continue

                        texto = extrair_texto_pdf(pdf_bytes)
                        barra_gemini = st.empty()
                        dados = chamar_gemini_com_progresso(texto, barra_gemini, get_script_run_ctx())
                        nome, url = executar_pipeline(dados, pdf_bytes=pdf_bytes, nome_arquivo=arquivo.name)
                        resultados[arquivo.name] = ("ok", {"nome": nome, "url": url, "json": dados})
                    except Exception as e:
                        traceback.print_exc()
                        resultados[arquivo.name] = ("erro", str(e))

                barra.progress(1.0, text="Concluído!")
            finally:
                sys.stdout = old_stdout

            st.divider()
            for nome_arq, (status, payload) in resultados.items():
                if status == "ok":
                    st.success(f"✅ {nome_arq} -> Planilha gerada: {payload['nome']}")
                    st.markdown(f"[🔗 Abrir no Google Sheets]({payload['url']})")
                    if mostrar_json:
                        with st.expander(f"JSON extraído — {nome_arq}"):
                            st.json(payload['json'])
                elif status == "duplicado":
                    st.warning(
                        f"⚠️ {nome_arq} — este PDF já foi carregado antes, como "
                        f"'{payload.get('usina', '?')}' ({payload.get('periodo_inicial', '?')} a "
                        f"{payload.get('periodo_final', '?')}) em {payload.get('data_processamento', '?')}. "
                        f"Não processado — marque 'Processar mesmo se já carregado' para forçar."
                    )
                else:
                    st.error(f"❌ {nome_arq} — {payload}")

# ------------------------------------------
# ABA 2: SAÚDE DAS USINAS
# ------------------------------------------
with tab_saude:
    st.markdown("""
    <div class="main-header">
        <span class="header-icon">🏭</span>
        <div>
            <h1>Saúde das Usinas</h1>
            <p>Painel gerencial de acompanhamento de CNPJs e dados das usinas — direto da planilha central.</p>
        </div>
    </div>
    """, unsafe_allow_html=True)

    col_refresh, _ = st.columns([1, 4])
    with col_refresh:
        if st.button("🔄 Atualizar dados", use_container_width=True):
            st.cache_data.clear()

    @st.cache_data(ttl=300, show_spinner="Carregando dados das usinas...")
    def _carregar_dados_saude():
        gc = gspread.service_account(filename=GOOGLE_SHEETS_CREDENTIALS)
        return gestao_creditos.carregar_dados(gc)

    try:
        dados_saude = _carregar_dados_saude()
    except Exception as e:
        st.error(f"Não foi possível carregar os dados da planilha: {e}")
        st.stop()

    df_usinas_cnpj = dados_saude["usinas_cnpj"]
    df_cliente_mensal = dados_saude["cliente_mensal"]
    df_saldo_atual = dados_saude["saldo_atual"]
    df_leads_atual = dados_saude["leads_atual"]

    if df_usinas_cnpj.empty or "cnpj" not in df_usinas_cnpj.columns:
        st.info("Nenhuma usina cadastrada na aba 'dim_usinas_cnpj' da planilha principal ainda.")
    else:
        cnpjs = sorted(c for c in df_usinas_cnpj["cnpj"].dropna().unique() if c)

        st.markdown("### 📈 Visão Geral por CNPJ")
        cols_cards = st.columns(3)
        indicadores_cnpjs = {}

        for index, cnpj in enumerate(cnpjs):
            ind = gestao_creditos.indicadores_cnpj(df_usinas_cnpj, df_cliente_mensal, df_saldo_atual, df_leads_atual, cnpj)
            indicadores_cnpjs[cnpj] = ind
            col_target = cols_cards[index % 3]

            with col_target:
                st.markdown(f"""
                <div class="card-gerencial">
                    <h3>🏢 {cnpj}</h3>
                    <div class="metric-row"><span># Usinas:</span> <strong>{ind['qtd_usinas']}</strong></div>
                    <div class="metric-row"><span>Capacidade:</span> <strong>{ind['capacidade']:,.0f} kWh</strong></div>
                    <div class="metric-row"><span>Ocupação:</span> <strong>{ind['ocupacao']:,.0f} kWh</strong></div>
                    <div class="metric-row"><span>% Ocupado:</span> <strong>{ind['percentual_ocupado']:.0f}%</strong></div>
                    <div class="metric-row"><span>Saldo total:</span> <strong>{ind['saldo']:,.0f} kWh</strong></div>
                    <div class="metric-row"><span>Meses de autonomia:</span> <strong>{ind['meses_autonomia']:.1f}</strong></div>
                    <div class="metric-row"><span>Compensando:</span> <strong>{ind['compensando']:,.0f} kWh</strong></div>
                    <div class="metric-row"><span>Aguard. Compensação:</span> <strong>{ind['aguardando_compensacao']:,.0f} kWh</strong></div>
                    <div class="metric-row"><span>Aguard. Rateio:</span> <strong>{ind['aguardando_rateio']:,.0f} kWh</strong></div>
                    <div class="metric-row"><span>Troca de Titularidade:</span> <strong>{ind['troca_titularidade']:,.0f} kWh</strong></div>
                    <div class="metric-row"><span>Ocupação Temporária:</span> <strong>{ind['ocupacao_temporaria']:,.0f} kWh ({ind['percentual_ocupado_temporario']:.0f}%)</strong></div>
                    <div class="metric-row"><span>Capacidade Emprestável:</span> <strong>{ind['capacidade_emprestavel_kwh']:,.0f} kWh</strong></div>
                </div>
                """, unsafe_allow_html=True)

                if st.button("🔍 Detalhar Usinas", key=f"btn_cnpj_{cnpj}", use_container_width=True):
                    st.session_state.cnpj_selecionado = cnpj

        # ---------------------------------------------------------
        # DETALHAMENTO (aparece ao clicar no botão do card)
        # ---------------------------------------------------------
        if st.session_state.cnpj_selecionado:
            st.divider()
            cnpj_sel = st.session_state.cnpj_selecionado
            ind_cnpj = indicadores_cnpjs.get(cnpj_sel) or gestao_creditos.indicadores_cnpj(
                df_usinas_cnpj, df_cliente_mensal, df_saldo_atual, df_leads_atual, cnpj_sel
            )
            st.markdown(f"### Detalhamento: {cnpj_sel}")

            if not ind_cnpj["usinas"]:
                st.warning(f"Nenhuma usina cadastrada para o CNPJ {cnpj_sel}.")
            else:
                linhas_tabela = []
                for ind_u in ind_cnpj["usinas"]:
                    caso = gestao_creditos.classificar_caso(ind_u["percentual_ocupado"], ind_u["meses_autonomia_usina"])
                    linhas_tabela.append({
                        "Usina": ind_u["usina"],
                        "Capacidade (kWh)": ind_u["capacidade"],
                        "Ocupação (kWh)": ind_u["ocupacao"],
                        "% Ocupado": ind_u["percentual_ocupado"],
                        "Saldo Beneficiárias (kWh)": ind_u["saldo_beneficiarias"],
                        "Saldo na UG (kWh)": ind_u["saldo_geradora"],
                        "Meses de Autonomia": ind_u["meses_autonomia_usina"],
                        "Compensando (kWh)": ind_u["compensando"],
                        "Aguard. Compensação (kWh)": ind_u["aguardando_compensacao"],
                        "Aguard. Rateio (kWh)": ind_u["aguardando_rateio"],
                        "Troca de Titularidade (kWh)": ind_u["troca_titularidade"],
                        "Ocupação Temporária (kWh)": ind_u["ocupacao_temporaria"],
                        "% Ocupado Temporário": ind_u["percentual_ocupado_temporario"],
                        "Capacidade Emprestável (kWh)": ind_u["capacidade_emprestavel_kwh"],
                        "Caso": f"{caso['caso'].upper()} — {caso['descricao']}",
                    })
                st.dataframe(pd.DataFrame(linhas_tabela), use_container_width=True, hide_index=True)

                dfs_clientes_por_usina = {
                    ind_u["usina"]: gestao_creditos.calcular_rateio_clientes(
                        df_cliente_mensal, df_saldo_atual, df_usinas_cnpj, df_leads_atual, ind_u["usina"]
                    )
                    for ind_u in ind_cnpj["usinas"]
                }

                apoio_ativo_key = f"apoio_ativo_{cnpj_sel}"
                apoio_ativo = st.session_state.get(apoio_ativo_key)
                resultado_apoio = None
                if apoio_ativo:
                    try:
                        resultado_apoio = gestao_creditos.simular_apoio_entre_usinas(
                            df_cliente_mensal, df_saldo_atual, df_usinas_cnpj, df_leads_atual,
                            apoio_ativo["usina_origem"], apoio_ativo["codigo_cliente"],
                            apoio_ativo["usina_apoio"], apoio_ativo["rateio_pct_apoio"],
                        )
                    except Exception as e:
                        st.warning(f"Não foi possível recalcular a simulação de apoio ativa: {e}")
                        del st.session_state[apoio_ativo_key]
                        apoio_ativo = None

                st.markdown("#### 👥 Clientes por usina")
                for ind_u in ind_cnpj["usinas"]:
                    with st.expander(f"{ind_u['usina']} — {ind_u['meses_autonomia_usina']:.1f} meses de autonomia"):
                        df_clientes = dfs_clientes_por_usina[ind_u["usina"]]
                        if apoio_ativo and resultado_apoio and ind_u["usina"] == apoio_ativo["usina_apoio"]:
                            df_clientes = resultado_apoio["df_apoio_completo"].copy()
                            idx_apoio = df_clientes.index[
                                df_clientes["codigo_cliente"].astype(str) == resultado_apoio["codigo_cliente"]
                            ]
                            df_clientes.loc[idx_apoio, "meses_apos_rateio"] = resultado_apoio["meses_apos_rateio_combinado"]
                        elif apoio_ativo and resultado_apoio and ind_u["usina"] == apoio_ativo["usina_origem"]:
                            df_clientes = df_clientes.copy()
                            idx_origem = df_clientes.index[
                                df_clientes["codigo_cliente"].astype(str) == resultado_apoio["codigo_cliente"]
                            ]
                            df_clientes.loc[idx_origem, "status"] = f"🤝 Apoiado por {apoio_ativo['usina_apoio']}"
                            df_clientes.loc[idx_origem, "meses_apos_rateio"] = resultado_apoio["meses_apos_rateio_combinado"]
                        if df_clientes.empty:
                            st.info("Sem dados de clientes para esta usina ainda.")
                        else:
                            st.caption(
                                "Edite o **Rateio Sugerido (%)** de um cliente pra travar esse valor — "
                                "os demais se reajustam automaticamente pra soma continuar em 100%."
                            )
                            col_tabela, col_reset = st.columns([5, 1])
                            versao_editor_key = f"editor_rateio_versao_{ind_u['usina']}"
                            versao_editor = st.session_state.get(versao_editor_key, 0)
                            if col_reset.button("↩️ Resetar", key=f"btn_reset_rateio_{ind_u['usina']}"):
                                versao_editor += 1
                                st.session_state[versao_editor_key] = versao_editor
                                st.rerun()

                            colunas_base = ["codigo_cliente", "status", "consumo_medio", "saldo",
                                             "meses_autonomia", "status_autonomia",
                                             "rateio_sugerido_pct", "meses_apos_rateio"]
                            df_editor_input = df_clientes[colunas_base].reset_index(drop=True)

                            editado = col_tabela.data_editor(
                                df_editor_input,
                                key=f"editor_rateio_{ind_u['usina']}_{versao_editor}",
                                num_rows="fixed",
                                hide_index=True,
                                use_container_width=True,
                                column_config={
                                    "codigo_cliente": st.column_config.TextColumn("Cliente", disabled=True),
                                    "status": st.column_config.TextColumn("Status", disabled=True),
                                    "consumo_medio": st.column_config.NumberColumn("Consumo Médio (kWh)", disabled=True, format="%.0f"),
                                    "saldo": st.column_config.NumberColumn("Saldo (kWh)", disabled=True, format="%.0f"),
                                    "meses_autonomia": st.column_config.NumberColumn("Meses de Autonomia", disabled=True, format="%.2f"),
                                    "status_autonomia": st.column_config.TextColumn("Situação", disabled=True),
                                    "rateio_sugerido_pct": st.column_config.NumberColumn(
                                        "Rateio Sugerido (%)", min_value=0, max_value=100, step=1,
                                        help="Edite pra travar o rateio deste cliente.",
                                    ),
                                    "meses_apos_rateio": st.column_config.NumberColumn("Meses Após Rateio Sugerido", disabled=True, format="%.2f"),
                                },
                            )

                            overrides = {
                                str(df_editor_input.loc[i, "codigo_cliente"]): editado.loc[i, "rateio_sugerido_pct"]
                                for i in range(len(df_editor_input))
                                if editado.loc[i, "rateio_sugerido_pct"] != df_editor_input.loc[i, "rateio_sugerido_pct"]
                            }

                            if overrides:
                                soma_travada = sum(overrides.values())
                                if soma_travada > 100:
                                    st.error(
                                        f"A soma dos rateios travados manualmente ({soma_travada:.0f}%) já passa de "
                                        f"100% — reduza algum valor antes de continuar."
                                    )
                                else:
                                    df_reajustado = gestao_creditos.reajustar_rateio_manual(
                                        df_clientes, ind_u["capacidade"], overrides
                                    )
                                    st.write("**Resultado após o ajuste manual:**")
                                    df_result_exibir = df_reajustado.copy()
                                    df_result_exibir["Rateio Sugerido (%)"] = df_result_exibir["rateio_sugerido_pct"].apply(lambda v: f"{v}%")
                                    st.dataframe(
                                        df_result_exibir[[
                                            "codigo_cliente", "Rateio Sugerido (%)", "meses_apos_rateio",
                                        ]].rename(columns={
                                            "codigo_cliente": "Cliente",
                                            "meses_apos_rateio": "Meses Após Rateio Sugerido",
                                        }),
                                        use_container_width=True, hide_index=True,
                                    )

                        if apoio_ativo and resultado_apoio and ind_u["usina"] == apoio_ativo["usina_origem"]:
                            st.info(
                                f"🤝 O cliente **{resultado_apoio['codigo_cliente']}** está recebendo apoio simulado "
                                f"da usina **{apoio_ativo['usina_apoio']}** ({resultado_apoio['rateio_pct_apoio']}% "
                                f"de rateio lá). **Meses de Crédito Após Rateio com Apoio: "
                                f"{resultado_apoio['meses_apos_rateio_combinado']:.2f}** "
                                f"(era {resultado_apoio['meses_apos_rateio_origem']:.2f} só com esta usina)."
                            )
                        elif apoio_ativo and resultado_apoio and ind_u["usina"] == apoio_ativo["usina_apoio"]:
                            st.info(
                                f"🤝 O cliente **{resultado_apoio['codigo_cliente']}** (marcado na tabela acima) é da "
                                f"usina **{apoio_ativo['usina_origem']}** e está simulado recebendo apoio daqui."
                            )

                        st.markdown("**🧪 Simular novos clientes**")
                        st.caption("Só para visualização — não grava nada, o rateio real continua sendo mudado manualmente na Coelba.")
                        qtd_simular = st.number_input(
                            "Quantos clientes simular?", min_value=0, max_value=10, value=0, step=1,
                            key=f"sim_qtd_{ind_u['usina']}",
                        )
                        if qtd_simular > 0:
                            novos_clientes_sim = []
                            for i in range(int(qtd_simular)):
                                col_nome, col_consumo = st.columns([2, 1])
                                nome = col_nome.text_input(
                                    f"Nome do cliente {i + 1}", value=f"Novo cliente {i + 1}",
                                    key=f"sim_nome_{ind_u['usina']}_{i}",
                                )
                                consumo = col_consumo.number_input(
                                    f"Consumo (kWh) — cliente {i + 1}", min_value=0.0, step=50.0,
                                    key=f"sim_consumo_{ind_u['usina']}_{i}",
                                )
                                novos_clientes_sim.append({"nome": nome, "consumo_3m": consumo})

                            if st.button("▶️ Simular", key=f"btn_simular_{ind_u['usina']}"):
                                sim = gestao_creditos.simular_novos_clientes(
                                    df_cliente_mensal, df_saldo_atual, df_usinas_cnpj, df_leads_atual,
                                    ind_u["usina"], novos_clientes_sim,
                                )
                                c1, c2, c3 = st.columns(3)
                                c1.metric("Geração da Usina", f"{sim['capacidade']:,.0f} kWh")
                                c2.metric(
                                    "Ocupação atual", f"{sim['ocupacao_atual']:,.0f} kWh",
                                    f"{sim['percentual_atual']:.0f}% ocupado",
                                )
                                delta_kwh = sim["ocupacao_simulada"] - sim["ocupacao_atual"]
                                c3.metric(
                                    "Ocupação simulada", f"{sim['ocupacao_simulada']:,.0f} kWh",
                                    f"+{delta_kwh:,.0f} kWh → {sim['percentual_simulado']:.0f}% ocupado",
                                )
                                if sim["percentual_simulado"] > 100:
                                    st.warning(
                                        f"⚠️ Com esses clientes, a ocupação passaria de 100% "
                                        f"({sim['percentual_simulado']:.0f}%) — não cabe todo mundo sem estourar a usina."
                                    )
                                st.write("Rateio sugerido com os novos clientes incluídos:")
                                df_sim_exibir = sim["df_simulado"].copy()
                                df_sim_exibir["Rateio Sugerido (%)"] = df_sim_exibir["rateio_sugerido_pct"].apply(lambda v: f"{v}%")
                                st.dataframe(
                                    df_sim_exibir[[
                                        "codigo_cliente", "status", "consumo_medio", "saldo",
                                        "meses_autonomia", "Rateio Sugerido (%)", "meses_apos_rateio",
                                    ]].rename(columns={
                                        "codigo_cliente": "Cliente", "status": "Status",
                                        "consumo_medio": "Consumo Médio (kWh)", "saldo": "Saldo (kWh)",
                                        "meses_autonomia": "Meses de Autonomia",
                                        "meses_apos_rateio": "Meses Após Rateio Sugerido",
                                    }),
                                    use_container_width=True, hide_index=True,
                                )

                st.markdown("#### 🤝 Sugestões de apoio entre usinas do CNPJ")
                st.caption("Sugestão para avaliação manual — nenhuma mudança de rateio é aplicada automaticamente.")
                sugestoes = gestao_creditos.sugestoes_apoio(df_usinas_cnpj, df_cliente_mensal, df_saldo_atual, df_leads_atual, cnpj_sel)

                if not sugestoes["usinas_doadoras"]:
                    st.info("Nenhuma usina com folga (mais de 4 meses de autonomia) neste CNPJ no momento.")
                else:
                    st.write("**Usinas doadoras** (podem ceder rateio ou receber mais clientes):")
                    st.dataframe(pd.DataFrame(sugestoes["usinas_doadoras"]), use_container_width=True, hide_index=True)

                    if sugestoes["propostas_redistribuicao"]:
                        st.write("**Proposta de redistribuição para os clientes mais críticos:**")
                        st.dataframe(
                            pd.DataFrame(sugestoes["propostas_redistribuicao"]),
                            use_container_width=True, hide_index=True,
                        )
                    else:
                        st.info("Nenhum cliente crítico (menos de 2 meses de autonomia) neste CNPJ no momento.")

                st.markdown("#### 🤝🔬 Simular Apoio entre Usinas")
                st.caption(
                    "Simula um cliente de uma usina recebendo apoio (rateio adicional) de outra usina do mesmo "
                    "CNPJ — mostra a situação nas duas usinas e o total de meses de crédito somando as duas. "
                    "Só para visualização, não grava nada."
                )
                if apoio_ativo:
                    st.success(
                        f"Simulação ativa: cliente **{apoio_ativo['codigo_cliente']}** (usina "
                        f"**{apoio_ativo['usina_origem']}**) recebendo **{apoio_ativo['rateio_pct_apoio']}%** de "
                        f"apoio da usina **{apoio_ativo['usina_apoio']}**. Abra os expanders das duas usinas acima "
                        f"pra ver o efeito."
                    )
                    if st.button("❌ Remover simulação de apoio", key=f"btn_remover_apoio_{cnpj_sel}"):
                        del st.session_state[apoio_ativo_key]
                        st.rerun()
                else:
                    usinas_cnpj_lista = [u["usina"] for u in ind_cnpj["usinas"]]
                    if len(usinas_cnpj_lista) < 2:
                        st.info("Esse CNPJ só tem uma usina — não dá pra simular apoio entre usinas diferentes.")
                    else:
                        col_origem, col_cliente, col_apoio, col_pct = st.columns([1.3, 1.3, 1.3, 1])
                        usina_origem_sel = col_origem.selectbox(
                            "Usina de origem", usinas_cnpj_lista, key=f"apoio_usina_origem_{cnpj_sel}"
                        )

                        df_origem_opcoes = dfs_clientes_por_usina.get(usina_origem_sel)
                        opcoes_cliente = (
                            df_origem_opcoes["codigo_cliente"].astype(str).tolist()
                            if df_origem_opcoes is not None and not df_origem_opcoes.empty else []
                        )
                        cliente_sel = (
                            col_cliente.selectbox("Cliente", opcoes_cliente, key=f"apoio_cliente_{cnpj_sel}")
                            if opcoes_cliente else None
                        )
                        if not opcoes_cliente:
                            col_cliente.caption("Sem clientes nessa usina.")

                        usinas_apoio_opcoes = [u for u in usinas_cnpj_lista if u != usina_origem_sel]
                        usina_apoio_sel = col_apoio.selectbox(
                            "Usina que vai apoiar", usinas_apoio_opcoes, key=f"apoio_usina_apoio_{cnpj_sel}"
                        )

                        rateio_pct_sel = col_pct.number_input(
                            "Rateio na usina de apoio (%)", min_value=0, max_value=100, value=10, step=1,
                            key=f"apoio_pct_{cnpj_sel}",
                        )

                        if cliente_sel and st.button("▶️ Simular Apoio", key=f"btn_simular_apoio_{cnpj_sel}"):
                            st.session_state[apoio_ativo_key] = {
                                "usina_origem": usina_origem_sel, "codigo_cliente": cliente_sel,
                                "usina_apoio": usina_apoio_sel, "rateio_pct_apoio": rateio_pct_sel,
                            }
                            st.rerun()

                st.divider()
                if st.button("📥 Gerar Planilha Gerencial", key=f"btn_gerencial_{cnpj_sel}", type="primary"):
                    with st.spinner(f"Gerando planilha gerencial de {cnpj_sel}..."):
                        try:
                            gc_gerencial = gspread.service_account(filename=GOOGLE_SHEETS_CREDENTIALS)
                            nome, url = gestao_creditos.gerar_planilha_gerencial(
                                gc_gerencial, df_usinas_cnpj, df_cliente_mensal, df_saldo_atual, df_leads_atual, cnpj_sel
                            )
                            st.success(f"Planilha '{nome}' gerada com sucesso!")
                            st.markdown(f"[🔗 Abrir no Google Sheets]({url})")
                        except Exception as e:
                            st.error(f"Erro ao gerar planilha gerencial: {e}")

            if st.button("Fechar Detalhamento", type="secondary"):
                st.session_state.cnpj_selecionado = None
                st.rerun()

# ------------------------------------------
# ABA 3: RELATÓRIOS CARREGADOS
# ------------------------------------------
with tab_relatorios:
    st.markdown("""
    <div class="main-header">
        <span class="header-icon">📋</span>
        <div>
            <h1>Relatórios Carregados</h1>
            <p>Controle de todos os relatórios Coelba já processados — PDF, período e opção de cancelar.</p>
        </div>
    </div>
    """, unsafe_allow_html=True)

    if st.button("🔄 Atualizar lista", key="btn_refresh_relatorios"):
        st.cache_data.clear()

    @st.cache_data(ttl=300, show_spinner="Carregando relatórios...")
    def _carregar_relatorios():
        gc = gspread.service_account(filename=GOOGLE_SHEETS_CREDENTIALS)
        return registro_relatorios.listar_relatorios(gc)

    try:
        df_relatorios = _carregar_relatorios()
    except Exception as e:
        st.error(f"Não foi possível carregar a lista de relatórios: {e}")
        st.stop()

    if df_relatorios.empty:
        st.info("Nenhum relatório registrado ainda. Relatórios processados a partir de agora aparecerão aqui.")
    else:
        for _, row in df_relatorios.iterrows():
            status = row.get("status", "")
            emoji = "🟢" if status == "ativo" else "⚪"
            titulo = f"{emoji} {row.get('usina', '?')} — {row.get('periodo_inicial', '?')} a {row.get('periodo_final', '?')} ({row.get('id_relatorio', '')})"

            with st.expander(titulo):
                col_a, col_b = st.columns(2)
                with col_a:
                    st.write(f"**CNPJ:** {row.get('cnpj', '')}")
                    st.write(f"**Arquivo:** {row.get('nome_arquivo', '')}")
                    st.write(f"**Processado em:** {row.get('data_processamento', '')}")
                    st.write(f"**Status:** {status}")
                    if status == "cancelado":
                        st.write(f"**Motivo do cancelamento:** {row.get('motivo_cancelamento', '')}")
                        st.write(f"**Cancelado em:** {row.get('data_cancelamento', '')}")
                with col_b:
                    if row.get("url_pdf_drive"):
                        st.markdown(f"[📄 Ver PDF original]({row['url_pdf_drive']})")
                    if row.get("url_planilha_auditoria"):
                        st.markdown(f"[📊 Ver planilha de auditoria]({row['url_planilha_auditoria']})")

                if status == "ativo":
                    id_rel = row["id_relatorio"]
                    chave_confirma = f"confirma_cancelar_{id_rel}"

                    if st.session_state.get(chave_confirma):
                        st.warning(
                            "Confirma o cancelamento? Isso remove os dados desse relatório das abas "
                            "centrais (histórico mensal, saldo e leads) e move a planilha de auditoria "
                            "e o PDF para a lixeira do Drive (reversível, não apaga de vez)."
                        )
                        motivo = st.text_input("Motivo do cancelamento (opcional)", key=f"motivo_{id_rel}")
                        col_sim, col_nao = st.columns(2)
                        with col_sim:
                            if st.button("✅ Confirmar cancelamento", key=f"sim_{id_rel}", type="primary"):
                                gc_cancel = gspread.service_account(filename=GOOGLE_SHEETS_CREDENTIALS)
                                with st.spinner("Cancelando relatório..."):
                                    resultado = registro_relatorios.cancelar_relatorio(gc_cancel, id_rel, motivo)
                                st.success(f"Relatório cancelado. Linhas removidas: {resultado['linhas_removidas']}")
                                st.session_state[chave_confirma] = False
                                st.cache_data.clear()
                                st.rerun()
                        with col_nao:
                            if st.button("Voltar", key=f"nao_{id_rel}"):
                                st.session_state[chave_confirma] = False
                                st.rerun()
                    else:
                        if st.button("🗑️ Cancelar este relatório", key=f"btn_cancelar_{id_rel}"):
                            st.session_state[chave_confirma] = True
                            st.rerun()
