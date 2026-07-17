"""
ingestar_relatorios.py
Processa relatórios Coelba (PDF) pela linha de comando, sem precisar do Streamlit:
extrai o texto, chama o Gemini e roda o pipeline completo (processador.executar_pipeline).

Uso (execute a partir da raiz do projeto):
    venv/Scripts/python.exe app/ingestar_relatorios.py "Relatórios/ITA 2.pdf" "Relatórios/ITA 5.pdf"
"""

import json
import sys
import time
from pathlib import Path

import fitz
import google.generativeai as genai
from google.api_core.retry import Retry as _GoogleRetry

import gspread

from config import GEMINI_API_KEY, GOOGLE_SHEETS_CREDENTIALS
from processador import executar_pipeline
import registro_relatorios

# Evita UnicodeEncodeError ao imprimir acentos/emojis quando a saída é redirecionada no Windows (cp1252).
sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")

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


def extrair_texto_pdf(pdf_bytes: bytes) -> str:
    texto = ""
    with fitz.open(stream=pdf_bytes, filetype="pdf") as pdf:
        for pagina in pdf:
            texto += pagina.get_text("text") + "\n"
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
    return json.loads(texto)


def _chamar_gemini_com_retry(texto: str, tentativas: int = 3) -> dict:
    """O Gemini às vezes retorna 503/504 por sobrecarga momentânea — tenta de novo antes de desistir."""
    ultimo_erro = None
    for tentativa in range(1, tentativas + 1):
        try:
            return chamar_gemini(texto)
        except Exception as e:
            ultimo_erro = e
            msg = str(e)
            if ("503" in msg or "504" in msg) and tentativa < tentativas:
                espera = 15 * tentativa
                print(f"  [aviso] Gemini instável ({msg[:60]}...). Tentativa {tentativa}/{tentativas}, aguardando {espera}s...")
                time.sleep(espera)
                continue
            raise
    raise ultimo_erro


def main(caminhos: list, forcar: bool = False):
    gc = gspread.service_account(filename=GOOGLE_SHEETS_CREDENTIALS)

    for caminho in caminhos:
        print(f"\n{'=' * 60}\nProcessando: {caminho}")
        try:
            pdf_bytes = Path(caminho).read_bytes()
            nome_arquivo = Path(caminho).name

            hash_pdf = registro_relatorios.calcular_hash(pdf_bytes)
            duplicado = registro_relatorios.verificar_duplicado(gc, hash_pdf)
            if duplicado and not forcar:
                print(
                    f"  [pulado] Este PDF já foi carregado como '{duplicado.get('usina', '?')}' "
                    f"({duplicado.get('periodo_inicial', '?')} a {duplicado.get('periodo_final', '?')}) "
                    f"em {duplicado.get('data_processamento', '?')}. Use --force para reprocessar mesmo assim."
                )
                continue

            texto = extrair_texto_pdf(pdf_bytes)
            print("  Texto extraído, chamando Gemini...")
            dados = _chamar_gemini_com_retry(texto)
            print("  JSON recebido, rodando pipeline...")
            nome, url = executar_pipeline(dados, pdf_bytes=pdf_bytes, nome_arquivo=nome_arquivo)
            print(f"  OK -> {nome} | {url}")
        except Exception as e:
            print(f"  ERRO: {e}")


if __name__ == "__main__":
    argumentos = sys.argv[1:]
    forcar_reprocessamento = "--force" in argumentos
    caminhos_pdf = [a for a in argumentos if a != "--force"]

    if not caminhos_pdf:
        print("Uso: python ingestar_relatorios.py [--force] <arquivo1.pdf> [arquivo2.pdf ...]")
        sys.exit(1)
    main(caminhos_pdf, forcar=forcar_reprocessamento)
