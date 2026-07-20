# ==============================================================================
# NEXUS STRATEGIC OS - ULTIMATE GOLD v10.0
# ------------------------------------------------------------------------------
# Plataforma de Decision Intelligence com Conselho de 20 Agentes de IA.
#
# NOVIDADES DESTA VERSÃO (v10.0):
#   - Dashboard executivo com gráficos interativos (Plotly): índice de risco
#     geral, ranking de risco por agente, métricas extraídas do relatório.
#   - Conselho ampliado de 15 para 20 agentes (incluindo Analista Preditivo,
#     Inteligência Competitiva, ESG, M&A e Auditor de Dados/Compliance).
#   - Projeção preditiva de cenários (pessimista/base/otimista) para os
#     próximos períodos: a IA estima as premissas de crescimento e o Python
#     faz o cálculo de composição juros-sobre-juros localmente (mais preciso
#     e auditável do que deixar o modelo "chutar" os números finais).
#   - Consulta de CNPJ aprofundada: além dos dados cadastrais, calculamos um
#     Índice de Saúde Cadastral (0-100) com base em situação, tempo de
#     mercado, capital social, porte e completude dos dados de contato.
#
# COMO RODAR (qualquer ambiente):
#   1) pip install -r requirements.txt
#   2) streamlit run app.py
#   Detalhes específicos de cada ambiente (Colab, Replit, VSCode) estão no
#   arquivo INSTRUCOES.md que acompanha este projeto.
# ==============================================================================

import streamlit as st
import re
import json
import math
import unicodedata
from datetime import datetime

# SDK OFICIAL NOVO DO GOOGLE. O pacote antigo "google.generativeai" foi
# descontinuado pelo Google — usar "google-genai" evita que o app pare de
# funcionar de uma hora para outra.
from google import genai
from google.genai import types
from google.genai.errors import APIError

# Leitura de documentos enviados pelo usuário
import pdfplumber
import docx as docx_lib

# Consulta de CNPJ (API pública gratuita)
import requests

# Dashboard / gráficos
import pandas as pd
import plotly.graph_objects as go


# ==============================================================================
# 1. CONFIGURAÇÃO VISUAL DA PÁGINA
# ==============================================================================
st.set_page_config(page_title="NEXUS ULTIMATE GOLD", page_icon="🏛️", layout="wide")

GOLD = "#D4AF37"
DARK_BG = "#0B0E14"
PANEL_BG = "#161B22"

st.markdown(f"""
    <style>
    .stApp {{ background-color: {DARK_BG}; color: white; }}
    input, textarea {{ background-color: white !important; color: black !important; font-weight: bold !important; }}
    label {{ color: {GOLD} !important; font-size: 1.05rem !important; font-weight: bold; }}
    .stMetric {{ background-color: {PANEL_BG}; border: 1px solid {GOLD}; padding: 15px; border-radius: 8px; }}
    .stTabs [data-baseweb="tab"] {{ color: {GOLD}; font-weight: bold; }}
    .stAlert {{ border-radius: 8px; }}
    </style>
    """, unsafe_allow_html=True)

# Template Plotly reaproveitado em todos os gráficos para manter a identidade visual
PLOTLY_TEMPLATE = go.layout.Template(
    layout=go.Layout(
        paper_bgcolor=PANEL_BG,
        plot_bgcolor=PANEL_BG,
        font=dict(color="white"),
        colorway=[GOLD, "#8FBFE0", "#E07A5F", "#81B29A", "#C9A9DD"],
        xaxis=dict(gridcolor="#2A2F3A"),
        yaxis=dict(gridcolor="#2A2F3A"),
    )
)


# ==============================================================================
# 2. DEFINIÇÃO DO CONSELHO DE 20 AGENTES
#    (nome, descrição, categoria — categoria só é usada para organizar a UI)
# ==============================================================================
CONSELHO = [
    ("Caçador de Vieses", "Identifica falhas de julgamento, ego e vieses cognitivos na decisão.", "Governança"),
    ("Arquiteto Exponencial", "Analisa disrupção tecnológica e aplicação de IA em até 18 meses.", "Tecnologia"),
    ("Estrategista Macro & Geopolítico", "Analisa juros, câmbio, inflação e riscos geopolíticos globais.", "Estratégia"),
    ("Conselho de Administração", "Foca em valuation, governança e retorno para acionistas.", "Governança"),
    ("Conselho Consultivo", "Traz inovação, benchmarking externo e mentoria de longo prazo.", "Estratégia"),
    ("Estrategista Core", "Aplica pensamento de primeiros princípios e análise de mercado.", "Estratégia"),
    ("CFO (Financeiro)", "Analisa margens, unit economics, fluxo de caixa e capital de giro.", "Financeiro"),
    ("Gestor de Riscos", "Aplica análise pré-mortem, cenários de estresse e antifragilidade.", "Risco"),
    ("Jurídico 360", "Avalia riscos trabalhistas, civis, tributários e de LGPD.", "Jurídico"),
    ("Marketing & Growth", "Foca em tração, posicionamento de marca e aquisição de clientes.", "Comercial"),
    ("Vendas & CRO", "Otimiza funil de vendas, conversão e receita recorrente.", "Comercial"),
    ("Supply Chain", "Avalia compras, logística, estoque e gestão de fornecedores.", "Operacional"),
    ("Contábil & Tributário", "Busca eficiência fiscal e redução legal da carga tributária.", "Financeiro"),
    ("RH & Performance", "Cuida de cultura organizacional, execução e gestão de talentos.", "Operacional"),
    ("Comércio Exterior", "Avalia oportunidades e riscos de exportação/importação.", "Comercial"),
    ("Analista Preditivo", "Projeta cenários futuros (base, otimista, pessimista) a partir das tendências identificadas.", "Preditivo"),
    ("Inteligência Competitiva", "Mapeia concorrentes diretos, benchmarks de mercado e ameaças competitivas.", "Estratégia"),
    ("ESG & Sustentabilidade", "Avalia riscos ambientais, sociais e de governança que afetam reputação e licença para operar.", "Governança"),
    ("Fusões & Aquisições (M&A)", "Avalia oportunidades de aquisição, venda, fusão ou parceria estratégica.", "Estratégia"),
    ("Auditor de Dados & Compliance", "Verifica consistência, qualidade e confiabilidade dos dados e documentos fornecidos.", "Governança"),
]

CONSELHO_DESC = "\n".join([f"{i+1}. {nome} [{cat}]: {desc}" for i, (nome, desc, cat) in enumerate(CONSELHO)])
NOMES_AGENTES = [nome for nome, _, _ in CONSELHO]


# ==============================================================================
# 3. FUNÇÕES AUXILIARES — DOCUMENTOS
# ==============================================================================

def sanitizar_nome_arquivo(texto: str) -> str:
    """Remove acentos, espaços e caracteres inválidos para usar em nome de arquivo."""
    if not texto:
        texto = "Relatorio"
    texto_normalizado = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode("ascii")
    texto_limpo = re.sub(r"[^a-zA-Z0-9_-]+", "_", texto_normalizado).strip("_")
    return texto_limpo or "Relatorio"


def extrair_texto_pdf(arquivo) -> str:
    """Extrai texto de um arquivo PDF enviado via st.file_uploader."""
    texto_paginas = []
    with pdfplumber.open(arquivo) as pdf:
        for pagina in pdf.pages:
            texto_pagina = pagina.extract_text() or ""
            texto_paginas.append(texto_pagina)
    return "\n".join(texto_paginas)


def extrair_texto_docx(arquivo) -> str:
    """Extrai texto de um arquivo Word (.docx), incluindo tabelas."""
    documento = docx_lib.Document(arquivo)
    partes = [paragrafo.text for paragrafo in documento.paragraphs]
    for tabela in documento.tables:
        for linha in tabela.rows:
            celulas = [celula.text for celula in linha.cells]
            partes.append(" | ".join(celulas))
    return "\n".join(partes)


def limitar_texto(texto: str, max_caracteres: int = 15000) -> str:
    """Evita estourar o limite de contexto do modelo em documentos muito grandes."""
    if len(texto) > max_caracteres:
        return texto[:max_caracteres] + "\n\n[...conteúdo truncado por limite de tamanho...]"
    return texto


# ==============================================================================
# 4. FUNÇÕES AUXILIARES — CNPJ (CONSULTA APROFUNDADA)
# ==============================================================================

def consultar_cnpj(cnpj: str) -> dict:
    """
    Consulta dados públicos e oficiais de uma empresa brasileira usando a
    BrasilAPI (https://brasilapi.com.br), que por sua vez consulta a base da
    Receita Federal. Gratuita, sem necessidade de chave de API.
    """
    cnpj_numeros = re.sub(r"\D", "", cnpj)
    if len(cnpj_numeros) != 14:
        raise ValueError("CNPJ inválido: informe os 14 dígitos (com ou sem pontuação).")

    url = f"https://brasilapi.com.br/api/cnpj/v1/{cnpj_numeros}"
    resposta = requests.get(url, timeout=15)
    if resposta.status_code == 404:
        raise ValueError("CNPJ não encontrado na base da Receita Federal.")
    resposta.raise_for_status()
    return resposta.json()


def formatar_dados_cnpj(dados: dict) -> str:
    """Transforma o JSON da BrasilAPI em texto organizado para o prompt da IA."""
    linhas = [
        f"Razão Social: {dados.get('razao_social', 'N/D')}",
        f"Nome Fantasia: {dados.get('nome_fantasia', 'N/D')}",
        f"CNPJ: {dados.get('cnpj', 'N/D')}",
        f"Matriz/Filial: {dados.get('descricao_identificador_matriz_filial', 'N/D')}",
        f"Situação Cadastral: {dados.get('descricao_situacao_cadastral', 'N/D')}",
        f"Motivo da Situação: {dados.get('motivo_situacao_cadastral', 'N/D')}",
        f"Data de Abertura: {dados.get('data_inicio_atividade', 'N/D')}",
        f"Porte: {dados.get('descricao_porte', 'N/D')}",
        f"Optante pelo Simples Nacional: {dados.get('opcao_pelo_simples', 'N/D')}",
        f"Optante pelo MEI: {dados.get('opcao_pelo_mei', 'N/D')}",
        f"Capital Social: R$ {dados.get('capital_social', 'N/D')}",
        f"Atividade Principal (CNAE): {dados.get('cnae_fiscal_descricao', 'N/D')}",
        f"Município/UF: {dados.get('municipio', 'N/D')}/{dados.get('uf', 'N/D')}",
        f"Natureza Jurídica: {dados.get('natureza_juridica', 'N/D')}",
    ]
    cnaes_sec = dados.get("cnaes_secundarios") or []
    if cnaes_sec:
        linhas.append("Atividades Secundárias:")
        for c in cnaes_sec[:8]:
            linhas.append(f"  - {c.get('descricao', 'N/D')}")
    socios = dados.get("qsa", [])
    if socios:
        linhas.append("Quadro Societário:")
        for socio in socios[:10]:
            linhas.append(f"  - {socio.get('nome_socio', 'N/D')} ({socio.get('qualificacao_socio', 'N/D')})")
    return "\n".join(linhas)


def calcular_indice_saude_cnpj(dados: dict):
    """
    Calcula um índice heurístico (0-100) de "saúde cadastral" da empresa,
    baseado só em dados públicos e objetivos. NÃO é um score de crédito
    oficial nem substitui análise financeira/jurídica profissional — é um
    indicador de apoio para priorizar pontos de atenção.
    Retorna (score_total, lista_de_fatores) onde cada fator é
    (nome, pontos_obtidos, pontos_maximos).
    """
    fatores = []

    # 1) Situação cadastral ativa — peso 35
    situacao = (dados.get("descricao_situacao_cadastral") or "").upper()
    pts_situacao = 35.0 if "ATIVA" in situacao else 0.0
    fatores.append(("Situação Cadastral Ativa", pts_situacao, 35.0))

    # 2) Tempo de mercado — peso 25 (satura em ~10 anos)
    anos = 0.0
    data_abertura = dados.get("data_inicio_atividade")
    if data_abertura:
        for formato in ("%Y-%m-%d", "%d/%m/%Y"):
            try:
                dt_abertura = datetime.strptime(data_abertura, formato)
                anos = (datetime.now() - dt_abertura).days / 365.25
                break
            except ValueError:
                continue
    pts_tempo = min(25.0, max(0.0, anos) * 2.5)
    fatores.append(("Tempo de Mercado", round(pts_tempo, 1), 25.0))

    # 3) Capital social — peso 15 (escala logarítmica, evita distorção por outliers)
    capital = dados.get("capital_social") or 0
    try:
        capital = float(capital)
    except (TypeError, ValueError):
        capital = 0.0
    pts_capital = min(15.0, math.log10(capital + 1) * 2.2) if capital > 0 else 0.0
    fatores.append(("Capital Social", round(pts_capital, 1), 15.0))

    # 4) Porte declarado — peso 10
    porte = (dados.get("descricao_porte") or "").upper()
    mapa_porte = {"DEMAIS": 10.0, "EMPRESA DE PEQUENO PORTE": 7.0, "MICRO EMPRESA": 5.0}
    pts_porte = mapa_porte.get(porte, 4.0)
    fatores.append(("Porte Declarado", pts_porte, 10.0))

    # 5) Completude dos dados de contato — peso 15
    tem_telefone = bool(dados.get("ddd_telefone_1"))
    tem_email = bool(dados.get("email"))
    pts_contato = (7.5 if tem_telefone else 0.0) + (7.5 if tem_email else 0.0)
    fatores.append(("Dados de Contato Completos", pts_contato, 15.0))

    score_total = round(min(100.0, sum(f[1] for f in fatores)), 1)
    return score_total, fatores


# ==============================================================================
# 5. FUNÇÕES AUXILIARES — MOTOR GEMINI
# ==============================================================================

def obter_cliente_genai(chave_api: str) -> genai.Client:
    return genai.Client(api_key=chave_api)


def escolher_modelo_disponivel(client: genai.Client) -> str:
    """Testa modelos em ordem de preferência até achar um que a chave possa usar."""
    modelos_preferidos = [
        "gemini-2.5-flash",
        "gemini-2.5-pro",
        "gemini-flash-latest",
        "gemini-3-flash",
        "gemini-3.1-flash-lite",
    ]
    for nome_modelo in modelos_preferidos:
        try:
            client.models.generate_content(
                model=nome_modelo,
                contents="ok",
                config=types.GenerateContentConfig(max_output_tokens=5),
            )
            return nome_modelo
        except Exception:
            continue
    return None


def montar_schema_resposta() -> types.Schema:
    """
    Define o formato estruturado (JSON) que pedimos à IA. Isso é o que
    permite construir o dashboard: em vez de só receber um texto livre,
    recebemos números e notas organizados que viram gráficos.
    """
    schema_agente = types.Schema(
        type=types.Type.OBJECT,
        properties={
            "nome": types.Schema(type=types.Type.STRING),
            "nota_risco": types.Schema(type=types.Type.NUMBER, description="0 (sem risco) a 10 (risco crítico)"),
            "resumo": types.Schema(type=types.Type.STRING, description="1-2 frases com o parecer desse agente"),
        },
        required=["nome", "nota_risco", "resumo"],
    )
    schema_metrica = types.Schema(
        type=types.Type.OBJECT,
        properties={
            "indicador": types.Schema(type=types.Type.STRING),
            "periodo": types.Schema(type=types.Type.STRING),
            "valor": types.Schema(type=types.Type.NUMBER),
        },
        required=["indicador", "periodo", "valor"],
    )
    schema_premissas = types.Schema(
        type=types.Type.OBJECT,
        properties={
            "metrica_base": types.Schema(type=types.Type.STRING, description="Nome da métrica usada de referência para a projeção"),
            "valor_base": types.Schema(type=types.Type.NUMBER, description="Último valor conhecido dessa métrica; use 100 se não houver dado numérico real (índice-base)"),
            "unidade_periodo": types.Schema(type=types.Type.STRING, description="Ex: trimestre, mês, ano"),
            "num_periodos": types.Schema(type=types.Type.INTEGER, description="Quantos períodos futuros projetar (recomendado 6)"),
            "crescimento_pessimista_pct": types.Schema(type=types.Type.NUMBER, description="Variação percentual por período no cenário pessimista (pode ser negativa)"),
            "crescimento_base_pct": types.Schema(type=types.Type.NUMBER, description="Variação percentual por período no cenário base"),
            "crescimento_otimista_pct": types.Schema(type=types.Type.NUMBER, description="Variação percentual por período no cenário otimista"),
            "justificativa": types.Schema(type=types.Type.STRING, description="Breve racional do Analista Preditivo para essas premissas"),
        },
        required=["metrica_base", "valor_base", "unidade_periodo", "num_periodos",
                   "crescimento_pessimista_pct", "crescimento_base_pct", "crescimento_otimista_pct"],
    )
    return types.Schema(
        type=types.Type.OBJECT,
        properties={
            "resumo_executivo": types.Schema(type=types.Type.STRING, description="3-5 frases com a essência do veredito"),
            "relatorio_markdown": types.Schema(type=types.Type.STRING, description="Relatório completo em Markdown seguindo a estrutura pedida"),
            "indice_risco_geral": types.Schema(type=types.Type.NUMBER, description="0 (sem risco) a 100 (risco crítico), síntese do Conselho"),
            "agentes": types.Schema(type=types.Type.ARRAY, items=schema_agente),
            "metricas_extraidas": types.Schema(type=types.Type.ARRAY, items=schema_metrica, description="Métricas numéricas encontradas no relatório/CNPJ fornecido; deixe vazio se não houver"),
            "premissas_projecao": schema_premissas,
        },
        required=["resumo_executivo", "relatorio_markdown", "indice_risco_geral", "agentes", "premissas_projecao"],
    )


def calcular_projecao(premissas: dict) -> pd.DataFrame:
    """
    Recebe as premissas de crescimento estimadas pela IA (Analista Preditivo)
    e calcula a projeção período a período em Python (juros compostos), para
    garantir que a matemática da projeção seja exata e auditável.
    """
    valor_base = float(premissas.get("valor_base", 100) or 100)
    n = int(premissas.get("num_periodos", 6) or 6)
    n = max(1, min(n, 24))
    taxa_pess = float(premissas.get("crescimento_pessimista_pct", -5) or 0) / 100
    taxa_base = float(premissas.get("crescimento_base_pct", 2) or 0) / 100
    taxa_otim = float(premissas.get("crescimento_otimista_pct", 8) or 0) / 100
    unidade = premissas.get("unidade_periodo", "período") or "período"

    linhas = []
    for i in range(0, n + 1):
        linhas.append({
            "periodo": "Atual" if i == 0 else f"{unidade.capitalize()} +{i}",
            "Pessimista": valor_base * ((1 + taxa_pess) ** i),
            "Base": valor_base * ((1 + taxa_base) ** i),
            "Otimista": valor_base * ((1 + taxa_otim) ** i),
        })
    return pd.DataFrame(linhas)


# ==============================================================================
# 6. FUNÇÕES DE GRÁFICO (DASHBOARD)
# ==============================================================================

def grafico_gauge(valor: float, titulo: str, faixa_max: float = 100) -> go.Figure:
    fig = go.Figure(go.Indicator(
        mode="gauge+number",
        value=valor,
        title={"text": titulo, "font": {"color": "white", "size": 16}},
        number={"font": {"color": GOLD}},
        gauge={
            "axis": {"range": [0, faixa_max], "tickcolor": "white"},
            "bar": {"color": GOLD},
            "bgcolor": PANEL_BG,
            "steps": [
                {"range": [0, faixa_max * 0.4], "color": "#3A1B1B"},
                {"range": [faixa_max * 0.4, faixa_max * 0.7], "color": "#3A331B"},
                {"range": [faixa_max * 0.7, faixa_max], "color": "#1B3A22"},
            ],
        },
    ))
    fig.update_layout(template=PLOTLY_TEMPLATE, height=280, margin=dict(t=50, b=10, l=30, r=30))
    return fig


def grafico_ranking_agentes(agentes: list) -> go.Figure:
    df = pd.DataFrame(agentes).sort_values("nota_risco", ascending=True)
    fig = go.Figure(go.Bar(
        x=df["nota_risco"],
        y=df["nome"],
        orientation="h",
        marker=dict(color=df["nota_risco"], colorscale=[[0, "#81B29A"], [0.5, GOLD], [1, "#E07A5F"]], cmin=0, cmax=10),
        text=df["nota_risco"].round(1),
        textposition="outside",
    ))
    fig.update_layout(
        template=PLOTLY_TEMPLATE, height=650,
        title="Nota de Risco por Agente (0 = sem risco, 10 = crítico)",
        xaxis=dict(range=[0, 10.5]), margin=dict(l=10, r=10, t=50, b=10),
    )
    return fig


def grafico_metricas(metricas: list) -> go.Figure:
    df = pd.DataFrame(metricas)
    fig = go.Figure()
    for indicador in df["indicador"].unique():
        sub = df[df["indicador"] == indicador]
        fig.add_trace(go.Bar(x=sub["periodo"], y=sub["valor"], name=indicador))
    fig.update_layout(template=PLOTLY_TEMPLATE, height=400, title="Métricas Extraídas do Relatório/CNPJ", barmode="group")
    return fig


def grafico_projecao(df: pd.DataFrame, metrica_nome: str) -> go.Figure:
    fig = go.Figure()
    cores = {"Pessimista": "#E07A5F", "Base": GOLD, "Otimista": "#81B29A"}
    for cenario, cor in cores.items():
        fig.add_trace(go.Scatter(x=df["periodo"], y=df[cenario], mode="lines+markers", name=cenario, line=dict(color=cor, width=3)))
    fig.update_layout(template=PLOTLY_TEMPLATE, height=420, title=f"Projeção Preditiva — {metrica_nome}")
    return fig


def grafico_saude_cnpj(fatores: list) -> go.Figure:
    nomes = [f[0] for f in fatores]
    obtidos = [f[1] for f in fatores]
    maximos = [f[2] for f in fatores]
    fig = go.Figure()
    fig.add_trace(go.Bar(y=nomes, x=maximos, orientation="h", name="Máximo possível", marker=dict(color="#2A2F3A")))
    fig.add_trace(go.Bar(y=nomes, x=obtidos, orientation="h", name="Pontuação obtida", marker=dict(color=GOLD)))
    fig.update_layout(template=PLOTLY_TEMPLATE, height=320, barmode="overlay", title="Composição do Índice de Saúde Cadastral", margin=dict(l=10, r=10, t=50, b=10))
    return fig


# ==============================================================================
# 7. BARRA LATERAL
# ==============================================================================
with st.sidebar:
    st.image("https://cdn-icons-png.flaticon.com/512/2103/2103633.png", width=60)
    st.title("Nexus Terminal")

    # Prioridade: campo digitado > st.secrets (se existir) > vazio.
    # st.secrets levanta exceção se não houver secrets.toml (comum no Colab),
    # por isso o try/except.
    try:
        chave_secrets = st.secrets.get("GOOGLE_API_KEY", "")
    except Exception:
        chave_secrets = ""
    google_key = st.text_input(
        "Sua Chave API do Google AI Studio:",
        value=chave_secrets,
        type="password",
        help="Gere gratuitamente em https://aistudio.google.com/app/apikey",
    )
    st.divider()
    st.info("**Conselho Ativo:**\n20 Especialistas de Classe Mundial")
    st.caption("Fontes de dados: texto livre, PDF, Word (.docx) e consulta aprofundada de CNPJ (Receita Federal via BrasilAPI).")
    with st.expander("Ver os 20 agentes"):
        for nome, desc, cat in CONSELHO:
            st.markdown(f"**{nome}** _{cat}_ — {desc}")


# ==============================================================================
# 8. INTERFACE PRINCIPAL
# ==============================================================================
st.title("🏛️ Nexus Strategic OS - ULTIMATE GOLD")
st.markdown("### Terminal de Inteligência Decisória, Governança e Analytics Preditivo")

col1, col2, col3, col4 = st.columns(4)
col1.metric("Governança", "PADRÃO OURO")
col2.metric("Inteligência", "20 AGENTES")
col3.metric("Análise", "360º (P/P/F)")
col4.metric("Predição", "3 CENÁRIOS")

st.divider()

empresa = st.text_input("Nome da Organização/Projeto:")
problema = st.text_area("DETALHE O DESAFIO ESTRATÉGICO:", height=200, placeholder="Descreva o dilema aqui...")

# ------------------------------------------------------------------------------
# 8.1 FONTES DE DADOS ADICIONAIS
# ------------------------------------------------------------------------------
st.markdown("#### 📎 Bases Materiais (opcional, mas recomendado)")
aba_upload, aba_cnpj = st.tabs(["📄 Relatório (PDF/Word)", "🏢 Consultar CNPJ (aprofundado)"])

texto_documento = ""
with aba_upload:
    arquivo_enviado = st.file_uploader(
        "Envie um relatório em PDF ou Word (.docx) para o Conselho analisar:",
        type=["pdf", "docx"],
    )
    if arquivo_enviado is not None:
        try:
            if arquivo_enviado.name.lower().endswith(".pdf"):
                texto_documento = extrair_texto_pdf(arquivo_enviado)
            else:
                texto_documento = extrair_texto_docx(arquivo_enviado)
            texto_documento = limitar_texto(texto_documento)
            if texto_documento.strip():
                st.success(f"Documento '{arquivo_enviado.name}' lido com sucesso ({len(texto_documento)} caracteres).")
                with st.expander("Ver texto extraído"):
                    st.text(texto_documento[:3000])
            else:
                st.warning("Não foi possível extrair texto (pode ser um PDF escaneado/imagem).")
        except Exception as erro_leitura:
            st.error(f"Falha ao ler o documento: {erro_leitura}")

dados_cnpj_texto = ""
with aba_cnpj:
    cnpj_input = st.text_input("CNPJ da empresa (só números ou com pontuação):", placeholder="00.000.000/0001-00")
    if st.button("🔎 Buscar CNPJ"):
        if not cnpj_input.strip():
            st.warning("Digite um CNPJ.")
        else:
            with st.spinner("Consultando base da Receita Federal..."):
                try:
                    dados_cnpj_brutos = consultar_cnpj(cnpj_input)
                    dados_cnpj_texto = formatar_dados_cnpj(dados_cnpj_brutos)
                    score_saude, fatores_saude = calcular_indice_saude_cnpj(dados_cnpj_brutos)

                    st.session_state["dados_cnpj_texto"] = dados_cnpj_texto
                    st.session_state["score_saude_cnpj"] = score_saude
                    st.session_state["fatores_saude_cnpj"] = fatores_saude
                    st.session_state["nome_empresa_cnpj"] = dados_cnpj_brutos.get("razao_social", "")

                    st.success("Empresa encontrada! Índice de saúde cadastral calculado abaixo.")
                except ValueError as erro_valor:
                    st.error(str(erro_valor))
                except requests.RequestException as erro_rede:
                    st.error(f"Erro de conexão ao consultar CNPJ: {erro_rede}")

    # Mostra o resultado (persistido na sessão) mesmo depois de trocar de aba
    if st.session_state.get("dados_cnpj_texto"):
        st.caption("⚠️ Índice heurístico baseado em dados públicos — não é um score de crédito oficial nem substitui análise financeira/jurídica profissional.")
        col_gauge, col_fatores = st.columns([1, 1.4])
        with col_gauge:
            st.plotly_chart(grafico_gauge(st.session_state["score_saude_cnpj"], "Índice de Saúde Cadastral"), use_container_width=True)
        with col_fatores:
            st.plotly_chart(grafico_saude_cnpj(st.session_state["fatores_saude_cnpj"]), use_container_width=True)
        with st.expander("Ver dados cadastrais completos"):
            st.text(st.session_state["dados_cnpj_texto"])

# Recupera dados de CNPJ já buscados anteriormente nesta sessão
if not dados_cnpj_texto:
    dados_cnpj_texto = st.session_state.get("dados_cnpj_texto", "")

st.divider()


# ==============================================================================
# 9. EXECUÇÃO DA CONSULTORIA
# ==============================================================================
if st.button("EXECUTAR CONSULTORIA ULTIMATE GOLD", type="primary"):
    if not google_key:
        st.error("ERRO: Preencha a chave API.")
    elif not problema.strip():
        st.error("ERRO: Descreva o desafio estratégico.")
    else:
        try:
            client = obter_cliente_genai(google_key)

            with st.status("Mobilizando Conselho de Elite (20 Agentes)...", expanded=True) as status:
                st.write("Validando chave e localizando motor disponível...")
                nome_modelo = escolher_modelo_disponivel(client)

                if not nome_modelo:
                    status.update(label="Falha na conexão", state="error", expanded=True)
                    st.error(
                        "Nenhum modelo Gemini respondeu com esta chave. "
                        "Verifique se a chave está correta e ativa em https://aistudio.google.com/app/apikey"
                    )
                else:
                    st.write(f"Conectado ao Motor Gold: **{nome_modelo}**")

                    blocos_contexto = []
                    if texto_documento.strip():
                        blocos_contexto.append(f"### RELATÓRIO ENVIADO PELO USUÁRIO (extraído de arquivo)\n{texto_documento}")
                    if dados_cnpj_texto.strip():
                        blocos_contexto.append(f"### DADOS OFICIAIS DA RECEITA FEDERAL (CNPJ)\n{dados_cnpj_texto}")
                    contexto_extra = "\n\n".join(blocos_contexto)
                    if not contexto_extra:
                        contexto_extra = "(Nenhum documento ou CNPJ foi fornecido; baseie-se apenas na descrição do desafio.)"

                    prompt_sistema = f"""
Você é o Nexus Ultimate Gold Board, composto por 20 especialistas:
{CONSELHO_DESC}

Analise para a empresa "{empresa or 'Não informado'}" o cenário fornecido, usando também
as bases materiais de dados quando disponíveis (relatório enviado e/ou dados de CNPJ).

O campo "relatorio_markdown" da sua resposta deve seguir esta estrutura, em Markdown:
1. AUDITORIA DE VIESES: o Caçador de Vieses identifica falhas lógicas e ego no desafio.
2. ANÁLISE EXPONENCIAL: o Arquiteto projeta a disrupção por IA e tecnologia em 18 meses.
3. INTELIGÊNCIA COMPETITIVA & ESG: riscos de mercado, concorrência e sustentabilidade.
4. DEBATE DIALÉTICO: confronto de ideias entre os 4 agentes mais relevantes para este caso.
5. VEREDITO FINAL: a decisão definitiva para maximizar lucro e minimizar riscos.
6. ROADMAP DE 90 DIAS: plano tático dividido em 72h, 30-60 dias e 90 dias (com KPIs).

Preencha também:
- "agentes": UM item para CADA um dos 20 especialistas listados acima (use o nome exato),
  com nota_risco (0-10) e um resumo curto do parecer dele para este caso específico.
- "metricas_extraidas": todo número relevante que você conseguir identificar no relatório
  ou nos dados de CNPJ fornecidos (ex: receita, margem, capital social). Deixe vazio ([])
  se não houver nenhum dado numérico nas fontes.
- "premissas_projecao": o Analista Preditivo deve estimar, com base nas tendências
  identificadas nas fontes (ou, na ausência de dados numéricos, em um raciocínio
  qualitativo conservador), as taxas de crescimento por período nos 3 cenários.
  Se não houver métrica numérica nas fontes, use valor_base = 100 (um índice) e
  descreva isso em "metrica_base" (ex: "Índice de saúde do negócio (base 100)").

Regra crítica: não invente números que não estejam nas fontes fornecidas ao
preencher "metricas_extraidas" — nesse campo, só dados reais extraídos.
Já em "premissas_projecao", estimativas são esperadas e devem vir acompanhadas
de justificativa.
"""
                    conteudo_usuario = f"Cenário: {problema}\n\n{contexto_extra}"

                    st.write("Conselho debatendo o cenário e estruturando o dashboard...")
                    resposta = None
                    try:
                        resposta = client.models.generate_content(
                            model=nome_modelo,
                            contents=[prompt_sistema, conteudo_usuario],
                            config=types.GenerateContentConfig(
                                temperature=0.7,
                                max_output_tokens=8192,
                                response_mime_type="application/json",
                                response_schema=montar_schema_resposta(),
                            ),
                        )
                    except APIError as erro_api:
                        status.update(label="Falha na geração", state="error", expanded=True)
                        st.error(f"O motor Gemini retornou um erro: {erro_api}")

                    if resposta is not None:
                        texto_bruto = getattr(resposta, "text", None)
                        if not texto_bruto:
                            status.update(label="Resposta bloqueada", state="error", expanded=True)
                            st.error(
                                "O modelo não retornou conteúdo (possível bloqueio de segurança "
                                "ou resposta vazia). Tente reformular o desafio estratégico."
                            )
                        else:
                            try:
                                dados_resposta = json.loads(texto_bruto)
                            except json.JSONDecodeError:
                                dados_resposta = None

                            if dados_resposta is None:
                                # Fallback de segurança: se por algum motivo o JSON vier
                                # malformado, ainda mostramos o texto puro em vez de falhar.
                                status.update(label="Consultoria Finalizada (modo texto)!", state="complete", expanded=False)
                                st.warning("Não foi possível montar o dashboard estruturado; exibindo relatório em texto simples.")
                                st.subheader("📑 Relatório Executivo Nexus Ultimate Gold")
                                st.markdown(texto_bruto)
                            else:
                                status.update(label="Consultoria Finalizada!", state="complete", expanded=False)
                                st.session_state["ultimo_resultado"] = dados_resposta
                                st.session_state["ultimo_empresa"] = empresa

        except Exception as e:
            st.error(f"Falha Crítica no Motor: {e}")


# ==============================================================================
# 10. EXIBIÇÃO DO RESULTADO (RELATÓRIO + DASHBOARD + PROJEÇÃO)
# ==============================================================================
if st.session_state.get("ultimo_resultado"):
    dados = st.session_state["ultimo_resultado"]
    empresa_nome = st.session_state.get("ultimo_empresa", "")

    st.divider()
    tab_relatorio, tab_dashboard, tab_projecao = st.tabs(
        ["📑 Relatório Narrativo", "📊 Dashboard Executivo", "🔮 Projeção Preditiva"]
    )

    with tab_relatorio:
        st.subheader("📑 Relatório Executivo Nexus Ultimate Gold")
        st.info(dados.get("resumo_executivo", ""))
        st.markdown(dados.get("relatorio_markdown", ""))

        nome_arquivo = sanitizar_nome_arquivo(empresa_nome)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M")
        st.download_button(
            "📥 Baixar Relatório Gold (texto)",
            dados.get("relatorio_markdown", ""),
            file_name=f"Nexus_Gold_{nome_arquivo}_{timestamp}.md",
        )
        st.download_button(
            "📥 Baixar Dados Completos (JSON)",
            json.dumps(dados, ensure_ascii=False, indent=2),
            file_name=f"Nexus_Gold_{nome_arquivo}_{timestamp}.json",
        )

    with tab_dashboard:
        st.subheader("📊 Dashboard Executivo")
        col_gauge, col_espaco = st.columns([1, 2])
        with col_gauge:
            st.plotly_chart(grafico_gauge(dados.get("indice_risco_geral", 0), "Índice de Risco Geral", 100), use_container_width=True)

        agentes = dados.get("agentes", [])
        if agentes:
            st.plotly_chart(grafico_ranking_agentes(agentes), use_container_width=True)
        else:
            st.warning("O modelo não retornou notas por agente desta vez.")

        metricas = dados.get("metricas_extraidas", [])
        if metricas:
            st.plotly_chart(grafico_metricas(metricas), use_container_width=True)
        else:
            st.caption("Nenhuma métrica numérica foi extraída das fontes fornecidas (envie um relatório ou consulte um CNPJ para enriquecer o dashboard).")

    with tab_projecao:
        st.subheader("🔮 Projeção Preditiva de Cenários")
        premissas = dados.get("premissas_projecao", {})
        if premissas:
            st.caption(premissas.get("justificativa", ""))
            df_projecao = calcular_projecao(premissas)
            st.plotly_chart(grafico_projecao(df_projecao, premissas.get("metrica_base", "Métrica")), use_container_width=True)

            with st.expander("Ver premissas usadas nesta projeção"):
                st.write(f"- **Métrica base:** {premissas.get('metrica_base')}")
                st.write(f"- **Valor inicial:** {premissas.get('valor_base')}")
                st.write(f"- **Crescimento pessimista/período:** {premissas.get('crescimento_pessimista_pct')}%")
                st.write(f"- **Crescimento base/período:** {premissas.get('crescimento_base_pct')}%")
                st.write(f"- **Crescimento otimista/período:** {premissas.get('crescimento_otimista_pct')}%")

            st.download_button(
                "📥 Baixar Projeção (CSV)",
                df_projecao.to_csv(index=False).encode("utf-8"),
                file_name=f"Nexus_Projecao_{sanitizar_nome_arquivo(empresa_nome)}.csv",
            )
        else:
            st.warning("O modelo não retornou premissas de projeção desta vez.")

st.divider()
st.caption("Nexus Strategic OS v10.0 | The Absolute Standard in Decision Intelligence")
