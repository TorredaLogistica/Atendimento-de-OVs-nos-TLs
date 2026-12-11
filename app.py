from __future__ import annotations

from io import BytesIO
from pathlib import Path
from datetime import date
import re
import unicodedata

import numpy as np
import pandas as pd
import streamlit as st
import plotly.graph_objects as go

st.set_page_config(page_title="Indicador de Atendimento de OVs nos TLs", page_icon="📦", layout="wide")

ABA_PADRAO = "BASE OVS"
NOME_ARQUIVO_PADRAO = "Base OVs TLs.parquet"
NOME_ARQUIVO_ATUALIZACAO = "atualizacao_base.txt"

def ler_informacao_atualizacao() -> str:
    """Lê o texto exibido no topo da barra lateral."""
    caminho = Path(__file__).resolve().parent / NOME_ARQUIVO_ATUALIZACAO
    if not caminho.exists():
        return "Atualização da base não informada."

    try:
        conteudo = caminho.read_text(encoding="utf-8").strip()
        return conteudo or "Atualização da base não informada."
    except Exception:
        return "Não foi possível ler a informação de atualização da base."


def normalizar_texto(valor: object) -> str:
    texto = "" if pd.isna(valor) else str(valor).strip()
    texto = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", texto).upper()


def localizar_coluna(colunas, candidatos, obrigatoria=True):
    mapa = {normalizar_texto(c): c for c in colunas}
    for candidato in candidatos:
        chave = normalizar_texto(candidato)
        if chave in mapa:
            return mapa[chave]
    if obrigatoria:
        raise ValueError(f"Coluna obrigatória não encontrada: {candidatos[0]}")
    return None


@st.cache_data(show_spinner=False)
def carregar_parquet(caminho: str) -> pd.DataFrame:
    return pd.read_parquet(caminho, engine="pyarrow")


def preparar_base(df: pd.DataFrame, data_referencia: pd.Timestamp) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    c_doc = localizar_coluna(df.columns, ["Doc. SD", "Documento SD", "OV"])
    c_pedido = localizar_coluna(df.columns, ["Data ped.", "Data pedido", "Data Pedido"])
    c_atendido = localizar_coluna(df.columns, ["Data atend.", "Data atendimento", "Data Atendida"])
    c_situacao = localizar_coluna(df.columns, ["Situação", "Situacao", "Status"])
    c_dif = localizar_coluna(df.columns, ["Dif. Dias", "Dif Dias", "Dias"], obrigatoria=False)

    for coluna in [c_pedido, c_atendido]:
        df[coluna] = pd.to_datetime(df[coluna], errors="coerce", dayfirst=True)

    # Garante uma OV por linha no indicador, evitando duplicidade acidental da base.
    df = df.dropna(subset=[c_doc]).drop_duplicates(subset=[c_doc], keep="last")

    df["Situação Normalizada"] = df[c_situacao].map(normalizar_texto)
    df["Pedido Atendido"] = df[c_atendido].notna()
    df["Pedido em Atendimento"] = ~df["Pedido Atendido"]

    if c_dif:
        dias_informados = pd.to_numeric(df[c_dif], errors="coerce")
    else:
        dias_informados = pd.Series(pd.NA, index=df.index, dtype="Float64")

    dias_calculados = (df[c_atendido].dt.normalize() - df[c_pedido].dt.normalize()).dt.days
    df["Dias para Atendimento"] = dias_informados.where(dias_informados.notna(), dias_calculados)

    # Contagem em dias úteis (segunda a sexta-feira), sem considerar feriados.
    data_final = data_referencia.normalize().to_datetime64().astype("datetime64[D]")
    dias_uteis = pd.Series(pd.NA, index=df.index, dtype="Int64")
    datas_validas = df[c_pedido].notna()
    if datas_validas.any():
        datas_inicio = (
            df.loc[datas_validas, c_pedido]
            .dt.normalize()
            .values.astype("datetime64[D]")
        )
        dias_uteis.loc[datas_validas] = np.busday_count(datas_inicio, data_final)
    df["Dias Úteis em Aberto"] = dias_uteis.clip(lower=0)
    df["Dias em Aberto"] = df["Dias Úteis em Aberto"]

    df["Faixa do Indicador"] = "Em atendimento"
    df.loc[df["Pedido Atendido"] & (df["Dias para Atendimento"] == 1), "Faixa do Indicador"] = "Atendido em D+1"
    df.loc[df["Pedido Atendido"] & (df["Dias para Atendimento"] == 2), "Faixa do Indicador"] = "Atendido em D+2"
    df.loc[df["Pedido Atendido"] & (df["Dias para Atendimento"] > 2), "Faixa do Indicador"] = "Atendido acima de D+2"
    df.loc[df["Pedido Atendido"] & (df["Dias para Atendimento"] <= 0), "Faixa do Indicador"] = "Atendido em D+0"
    df["Em Atraso"] = df["Pedido em Atendimento"] & (df["Dias Úteis em Aberto"] > 1)
    df["No Prazo"] = df["Pedido em Atendimento"] & (df["Dias Úteis em Aberto"] <= 1)

    return df


def lista_opcoes(df, coluna):
    if coluna not in df.columns:
        return []
    return sorted(df[coluna].dropna().astype(str).str.strip().replace("", pd.NA).dropna().unique().tolist())


def excel_para_download(df: pd.DataFrame) -> bytes:
    saida = BytesIO()
    exportar = df.copy()
    for coluna in exportar.columns:
        if pd.api.types.is_datetime64_any_dtype(exportar[coluna]):
            exportar[coluna] = exportar[coluna].dt.date
    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        exportar.to_excel(writer, index=False, sheet_name="Dados Filtrados")
        ws = writer.book["Dados Filtrados"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = cell.font.copy(bold=True, color="FFFFFF")
            cell.fill = __import__("openpyxl").styles.PatternFill("solid", fgColor="C00000")
        for coluna in ws.columns:
            letra = coluna[0].column_letter
            maior = min(max(len(str(c.value or "")) for c in coluna) + 2, 45)
            ws.column_dimensions[letra].width = maior
    return saida.getvalue()


st.title("📦 Indicador de Atendimento de OVs nos TLs")



CAMINHO_BASE = Path(__file__).resolve().parent / NOME_ARQUIVO_PADRAO


if not CAMINHO_BASE.exists():
    st.error(
        f'O arquivo "{NOME_ARQUIVO_PADRAO}" não foi encontrado no repositório. '
        'Salve o arquivo Parquet na mesma pasta do arquivo app.py.'
    )
    st.stop()

try:
    nome_arquivo = CAMINHO_BASE.name
    df_original = carregar_parquet(str(CAMINHO_BASE))
except Exception as erro:
    st.error(f"Não foi possível ler o arquivo Parquet: {erro}")
    st.stop()

c_pedido = localizar_coluna(df_original.columns, ["Data ped.", "Data pedido", "Data Pedido"])
datas_pedido = pd.to_datetime(df_original[c_pedido], errors="coerce", dayfirst=True)
if datas_pedido.notna().sum() == 0:
    st.error("A coluna de Data do pedido não possui nenhuma data válida.")
    st.stop()
data_min = datas_pedido.min().date()
data_max = datas_pedido.max().date()

periodos_disponiveis = sorted(datas_pedido.dropna().dt.to_period("M").unique().tolist(), reverse=True)
if not periodos_disponiveis:
    st.error("Nenhum mês de referência foi encontrado na base.")
    st.stop()
periodo_atual = pd.Timestamp.today().to_period("M")
if periodo_atual not in periodos_disponiveis:
    periodos_disponiveis.insert(0, periodo_atual)
periodo_padrao = periodo_atual
# Consulta o estado anterior do filtro para desabilitar imediatamente o Mês de referência.
a_faturar_no_estado = any(
    normalizar_texto(valor) == "A FATURAR"
    for valor in st.session_state.get("filtro_situacao", [])
)

with st.sidebar:
    informacao_atualizacao = ler_informacao_atualizacao()
    st.markdown(
        f"""
        <div style="
            margin: 0 0 1.15rem 0;
            padding: 0.70rem 0.80rem;
            border-radius: 8px;
            background-color: #ffffff;
            border: 1px solid #d7dce2;
            color: #111111;
            font-size: 0.96rem;
            line-height: 1.35;
        ">
            {informacao_atualizacao}
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.header("Visualização")
    visualizacao = st.radio("Selecione a consulta", ["📅 Visão Diária", "📊 Evolução Mensal"], label_visibility="collapsed")
    st.header("Filtros")
    periodo_selecionado = st.selectbox(
        "Mês de referência",
        periodos_disponiveis,
        index=periodos_disponiveis.index(periodo_padrao),
        format_func=lambda p: p.strftime("%m/%Y"),
        disabled=(visualizacao == "📊 Evolução Mensal" or a_faturar_no_estado),
        help=(
            "Na Evolução Mensal, o mês é controlado automaticamente. "
            "Na Visão Diária, o filtro também fica desabilitado quando A Faturar "
            "é selecionado, pois essa consulta considera todos os meses."
        ),
    )
    periodo_referencia = (
        periodo_atual if visualizacao == "📊 Evolução Mensal" else periodo_selecionado
    )

    # Filtro de Canal exibido logo abaixo do mês de referência.
    c_canal = localizar_coluna(df_original.columns, ["Canal"], obrigatoria=False)
    opcoes_canal = lista_opcoes(df_original, c_canal) if c_canal else []
    canais_selecionados = st.multiselect(
        "Canal / Operação",
        opcoes_canal,
        placeholder="Selecione o Canal",
        help="Selecione uma ou mais operações. Sem seleção, todos os canais serão considerados.",
    )

    # Situação fica logo abaixo de Canal / Operação para facilitar a consulta.
    c_situacao_filtro = localizar_coluna(
        df_original.columns, ["Situação", "Situacao", "Status"]
    )
    opcoes_situacao = lista_opcoes(df_original, c_situacao_filtro)
    situacoes_selecionadas = st.multiselect(
        "Situação do Pedido",
        opcoes_situacao,
        placeholder="Selecione a Situação",
        help=(
            "Ao selecionar A Faturar na Visão Diária, o indicador desconsidera "
            "o Mês de referência e exibe os pedidos de todos os meses disponíveis."
        ),
        key="filtro_situacao",
    )
    a_faturar_selecionado = any(
        normalizar_texto(valor) == "A FATURAR" for valor in situacoes_selecionadas
    )
    if a_faturar_selecionado and visualizacao == "📅 Visão Diária":
        st.success("✅ A Faturar ativo: exibindo pedidos de todos os meses.")
    elif any(normalizar_texto(valor) == "A FATURAR" for valor in opcoes_situacao):
        st.info("💡 Selecione A Faturar para consultar todos os pedidos pendentes, independentemente do mês.")

    busca = st.text_input("Buscar OV", placeholder="Digite o número da OV")
    data_pedido_filtro = st.date_input("Data do pedido", value=None, min_value=data_min, max_value=max(data_max, date.today()), format="DD/MM/YYYY", disabled=visualizacao == "📊 Evolução Mensal")

# A orientação interativa aparece somente na Visão Diária.
# Na Evolução Mensal, mantém o texto simples utilizado anteriormente.
if visualizacao == "📅 Visão Diária":
    st.markdown("""
    <style>
    .instrucao-cards {
        margin: 0.35rem 0 1.25rem 0;
        padding: 0.95rem 1.15rem;
        border-left: 6px solid #c00000;
        border-radius: 10px;
        background: linear-gradient(90deg, #fff1f1 0%, #ffffff 100%);
        box-shadow: 0 3px 10px rgba(192, 0, 0, 0.10);
        color: #252733;
    }
    .instrucao-cards .descricao {
        display: block;
        margin-bottom: 0.35rem;
        color: #5f6368;
        font-size: 0.98rem;
    }
    .instrucao-cards .acao {
        display: block;
        color: #9b0000;
        font-size: 1.05rem;
        font-weight: 700;
    }
    </style>
    <div class="instrucao-cards">
        <span class="descricao">
            Monitore os pedidos atendidos por prazo e os pedidos que ainda estão em atendimento.
        </span>
        <span class="acao">
            Selecione um dos cards abaixo para abrir a visão por Canal e consultar o detalhamento de TeleVendas, Ecommerce, Flex e PME.
        </span>
    </div>
    """, unsafe_allow_html=True)
else:
    st.caption(
        "Monitoramento dos pedidos atendidos por prazo e dos pedidos ainda em atendimento, "
        "com seleção por Canal"
    )
try:
    # A data de referência deixou de ser um filtro visível e passa a ser a data atual.
    df = preparar_base(df_original, pd.Timestamp.today().normalize())
except Exception as erro:
    st.error(f"Erro no tratamento da base: {erro}")
    st.stop()

c_status_sap = localizar_coluna(
    df.columns,
    ["Status SAP", "Status do SAP", "Status do pedido SAP", "Status pedido SAP",
     "Situação SAP", "Descrição Status SAP", "Descrição do Status SAP", "Status_SAP"],
    obrigatoria=False,
)

# Filtros comuns às duas visualizações.
with st.sidebar:
    selecoes = {c_situacao_filtro: situacoes_selecionadas}
    for coluna, titulo in [("Reg.", "Região/UF"), ("Org. vendas", "Organização de vendas")]:
        opcoes = lista_opcoes(df, coluna)
        if opcoes:
            selecoes[coluna] = st.multiselect(titulo, opcoes)
    opcoes_status_sap = lista_opcoes(df, c_status_sap) if c_status_sap is not None else []
    status_sap_selecionados = st.multiselect(
        "Status SAP",
        opcoes_status_sap,
        key="filtro_status_sap",
        placeholder="Selecione o Status SAP" if opcoes_status_sap else "Sem status disponíveis",
        disabled=not opcoes_status_sap,
        help="Sem seleção, todos os status SAP são considerados.",
    )
    if c_status_sap is not None:
        selecoes[c_status_sap] = status_sap_selecionados
    st.caption(f"Fonte automática: {nome_arquivo}")
base_filtrada = df.copy()
if c_canal and canais_selecionados:
    base_filtrada = base_filtrada[
        base_filtrada[c_canal].astype(str).str.strip().isin(canais_selecionados)
    ]

for coluna, valores in selecoes.items():
    if valores:
        base_filtrada = base_filtrada[
            base_filtrada[coluna].astype(str).str.strip().isin(valores)
        ]
if busca.strip():
    c_doc_busca = localizar_coluna(base_filtrada.columns, ["Doc. SD", "Documento SD", "OV"])
    base_filtrada = base_filtrada[base_filtrada[c_doc_busca].astype(str).str.contains(busca.strip(), case=False, na=False, regex=False)]
# Na Visão Diária, A Faturar consulta todos os meses e ignora somente o filtro de mês.
if visualizacao == "📅 Visão Diária" and a_faturar_selecionado:
    filtrado = base_filtrada.copy()
else:
    filtrado = base_filtrada[
        base_filtrada[c_pedido].dt.to_period("M") == periodo_referencia
    ].copy()

if data_pedido_filtro is not None and visualizacao == "📅 Visão Diária":
    filtrado = filtrado[filtrado[c_pedido].dt.normalize() == pd.Timestamp(data_pedido_filtro).normalize()]

if visualizacao == "📊 Evolução Mensal":
    periodo_acumulado = st.radio(
        "Período Acumulado:",
        [3, 6, 9, 12],
        index=0,
        horizontal=True,
        key="periodo_acumulado_evolucao",
        help="O período termina no mês atual e considera os meses anteriores.",
    )
    inicio_periodo = periodo_referencia - (periodo_acumulado - 1)
    base_evolucao = base_filtrada[base_filtrada[c_pedido].dt.to_period("M").between(inicio_periodo, periodo_referencia)].copy()
    base_evolucao["Período"] = base_evolucao[c_pedido].dt.to_period("M")
    linhas=[]
    for periodo in pd.period_range(inicio_periodo, periodo_referencia, freq="M"):
        dados_mes=base_evolucao[base_evolucao["Período"] == periodo]
        total_pedidos_mes=len(dados_mes)
        atendido=dados_mes["Pedido Atendido"]
        dias=dados_mes["Dias para Atendimento"]
        def pct_total(cond):
            return int(cond.sum()) / total_pedidos_mes * 100 if total_pedidos_mes else 0.0
        linhas.append({
            "Mês":periodo.strftime("%m/%Y"),
            "Até D+0":pct_total(atendido & (dias <= 0)),
            "Até D+1":pct_total(atendido & (dias <= 1)),
            "Até D+2":pct_total(atendido & (dias <= 2)),
            # Faixa final acumulada: inclui D+0, D+1, D+2 e acima de D+2.
            "Acima de D+2":pct_total(atendido),
            "Total Pedidos":total_pedidos_mes,
        })
    evolucao=pd.DataFrame(linhas)
    total_pedidos_ac=len(base_evolucao)
    atendido_ac=base_evolucao["Pedido Atendido"]
    dias_ac=base_evolucao["Dias para Atendimento"]
    def pct_ac(cond):
        return int(cond.sum()) / total_pedidos_ac * 100 if total_pedidos_ac else 0.0
    st.subheader(f"Indicadores Consolidados — Acumulado ({periodo_acumulado} meses)")
    c1,c2,c3,c4,c5=st.columns(5)
    c1.metric("Até D+0", f"{pct_ac(atendido_ac & (dias_ac <= 0)):.2f}%".replace('.',','))
    c2.metric("Até D+1", f"{pct_ac(atendido_ac & (dias_ac <= 1)):.2f}%".replace('.',','))
    c3.metric("Até D+2", f"{pct_ac(atendido_ac & (dias_ac <= 2)):.2f}%".replace('.',','))
    c4.metric("Acima de D+2", f"{pct_ac(atendido_ac):.2f}%".replace('.',','))
    c5.metric("Total Pedidos", f"{len(base_evolucao):,}".replace(',','.'))
    st.info("Percentuais calculados sobre o total de pedidos, seguindo a mesma base da Visão Diária. Os SLAs são acumulativos: Até D+0; Até D+1; Até D+2; e Acima de D+2, que reúne todos os pedidos atendidos.")
    st.subheader("Evolução SLA %")
    fig=go.Figure()
    for coluna,cor in [("Até D+0","#0068C9"),("Até D+1","#008000"),("Até D+2","#FF2B2B"),("Acima de D+2","#7C3AED")]:
        fig.add_trace(go.Scatter(x=evolucao["Mês"],y=evolucao[coluna],mode="lines+markers+text",name=coluna,line=dict(color=cor,width=3),marker=dict(size=8),text=[f"{v:.1f}%" for v in evolucao[coluna]],textposition="top center",hovertemplate="%{x}<br>"+coluna+": %{y:.1f}%<extra></extra>"))
    fig.update_layout(height=520,margin=dict(l=20,r=20,t=20,b=20),xaxis_title="Mês de referência",yaxis_title="Percentual (%)",yaxis=dict(range=[0,105],ticksuffix="%",gridcolor="#E5E7EB"),hovermode="x unified",legend=dict(orientation="h",yanchor="bottom",y=1.02,xanchor="left",x=0))
    st.plotly_chart(fig,use_container_width=True)
    st.subheader("Base mensal do indicador")
    tabela=evolucao.copy()
    for coluna in ["Até D+0","Até D+1","Até D+2","Acima de D+2"]:
        tabela[coluna]=tabela[coluna].map(lambda v:f"{v:.1f}%".replace('.',','))
    st.dataframe(tabela,use_container_width=True,hide_index=True)
    st.stop()

m_d0 = int(((filtrado["Pedido Atendido"]) & (filtrado["Dias para Atendimento"] == 0)).sum())
m_d1 = int(((filtrado["Pedido Atendido"]) & (filtrado["Dias para Atendimento"] == 1)).sum())
m_d2 = int(((filtrado["Pedido Atendido"]) & (filtrado["Dias para Atendimento"] == 2)).sum())
m_acima = int(((filtrado["Pedido Atendido"]) & (filtrado["Dias para Atendimento"] > 2)).sum())
m_em_atendimento = int(filtrado["Pedido em Atendimento"].sum())
m_no_prazo = int(filtrado["No Prazo"].sum())
m_atraso = int(filtrado["Em Atraso"].sum())

# Cards clicáveis: funcionam como botões para filtrar a tabela detalhada.
st.markdown("""
<style>
/* Cards no padrão visual do modelo enviado */
div[data-testid="stButton"] {
    width: 100%;
}
div[data-testid="stButton"] button,
div[data-testid="stButton"] button[kind="secondary"],
div[data-testid="stButton"] .stBaseButton-secondary {
    width: 100% !important;
    min-height: 110px !important;
    height: auto !important;
    padding: 9px 8px !important;
    border: 1px solid #d5d7db !important;
    border-radius: 10px !important;
    background: #ffffff !important;
    color: #101828 !important;
    box-shadow: none !important;
    transition: border-color 0.15s ease, background-color 0.15s ease !important;
}
div[data-testid="stButton"] button p,
div[data-testid="stButton"] button span,
div[data-testid="stButton"] button div {
    margin: 0 !important;
    padding: 0 !important;
    color: inherit !important;
    font-size: 17px !important;
    font-weight: 400 !important;
    line-height: 1.82 !important;
    text-align: center !important;
    white-space: pre-line !important;
    overflow: visible !important;
    text-overflow: clip !important;
}
div[data-testid="stButton"] button strong {
    font-weight: 700 !important;
}
div[data-testid="stButton"] button:hover,
div[data-testid="stButton"] .stBaseButton-secondary:hover {
    border-color: #8f949c !important;
    background: #fafafa !important;
    color: #101828 !important;
    transform: none !important;
    box-shadow: none !important;
}
div[data-testid="stButton"] button[kind="primary"],
div[data-testid="stButton"] .stBaseButton-primary {
    border: 1px solid #b00000 !important;
    background: #fff3f3 !important;
    color: #9b0000 !important;
    box-shadow: none !important;
}
@media (max-width: 1200px) {
    div[data-testid="stButton"] button,
    div[data-testid="stButton"] .stBaseButton-secondary,
    div[data-testid="stButton"] .stBaseButton-primary {
        min-height: 104px !important;
        padding: 7px 5px !important;
    }
    div[data-testid="stButton"] button p,
    div[data-testid="stButton"] button span,
    div[data-testid="stButton"] button div {
        font-size: 15px !important;
        line-height: 1.70 !important;
    }
}
</style>
""", unsafe_allow_html=True)

if "card_selecionado" not in st.session_state:
    st.session_state.card_selecionado = None
if "canal_card_selecionado" not in st.session_state:
    st.session_state.canal_card_selecionado = None

def alternar_card(nome):
    st.session_state.card_selecionado = None if st.session_state.card_selecionado == nome else nome
    # Sempre que o card principal mudar, remove o detalhamento por canal anterior.
    st.session_state.canal_card_selecionado = None

def alternar_canal_card(canal):
    st.session_state.canal_card_selecionado = (
        None if st.session_state.canal_card_selecionado == canal else canal
    )

total_pedidos = len(filtrado)

def percentual_sobre_total(valor):
    return (valor / total_pedidos * 100) if total_pedidos else 0.0

cards = [
    ("d0", "SLA D+0", m_d0),
    ("d1", "SLA D+1", m_d1),
    ("d2", "SLA D+2", m_d2),
    ("acima_d2", "SLA Acima de D+2", m_acima),
    ("em_atendimento", "Em Atendimento", m_em_atendimento),
    ("no_prazo", "No Prazo", m_no_prazo),
    ("em_atraso", "Em Atraso", m_atraso),
]
colunas_cards = st.columns(7)
for coluna_card, (chave, titulo, valor) in zip(colunas_cards, cards):
    selecionado = st.session_state.card_selecionado == chave
    percentual = percentual_sobre_total(valor)
    rotulo_card = (
        f"**{titulo}**\n"
        f"{valor:,}\n"
        f"{percentual:.1f}% do total"
    ).replace(",", "X").replace(".", ",").replace("X", ".")
    coluna_card.button(
        rotulo_card,
        key=f"card_{chave}",
        type="primary" if selecionado else "secondary",
        use_container_width=True,
        on_click=alternar_card,
        args=(chave,),
        help="Clique para filtrar a tabela. Clique novamente para remover o filtro.",
    )

card_ativo = st.session_state.card_selecionado

# Quatro cards de detalhamento por Canal aparecem somente após a seleção
# de um dos cards principais de SLA/status.
def mascara_card(base: pd.DataFrame, chave: str) -> pd.Series:
    if chave == "d0":
        return base["Pedido Atendido"] & (base["Dias para Atendimento"] == 0)
    if chave == "d1":
        return base["Pedido Atendido"] & (base["Dias para Atendimento"] == 1)
    if chave == "d2":
        return base["Pedido Atendido"] & (base["Dias para Atendimento"] == 2)
    if chave == "acima_d2":
        return base["Pedido Atendido"] & (base["Dias para Atendimento"] > 2)
    if chave == "em_atendimento":
        return base["Pedido em Atendimento"]
    if chave == "no_prazo":
        return base["No Prazo"]
    if chave == "em_atraso":
        return base["Em Atraso"]
    return pd.Series(True, index=base.index)

if card_ativo:
    st.markdown("#### Visão por Canal")
    canais_cards = [
        ("TeleVendas", "TeleVendas"),
        ("E-Commerce", "Ecommerce"),
        ("Flex", "Flex"),
        ("PME", "PME"),
    ]
    colunas_canais = st.columns(4)
    mascara_ativa = mascara_card(filtrado, card_ativo)

    for coluna_canal, (valor_canal, titulo_canal) in zip(colunas_canais, canais_cards):
        base_canal = filtrado[
            filtrado["Canal"].astype(str).str.strip().str.casefold()
            == valor_canal.casefold()
        ]
        valor_canal_card = int(mascara_card(base_canal, card_ativo).sum())
        total_canal = len(base_canal)
        percentual_canal = (valor_canal_card / total_canal * 100) if total_canal else 0.0
        canal_selecionado = st.session_state.canal_card_selecionado == valor_canal
        rotulo_canal = (
            f"**{titulo_canal}**\n"
            f"{valor_canal_card:,}\n"
            f"{percentual_canal:.1f}% do canal"
        ).replace(",", "X").replace(".", ",").replace("X", ".")
        coluna_canal.button(
            rotulo_canal,
            key=f"canal_card_{card_ativo}_{valor_canal}",
            type="primary" if canal_selecionado else "secondary",
            use_container_width=True,
            on_click=alternar_canal_card,
            args=(valor_canal,),
            help=(
                "Clique para filtrar a tabela pelo Canal. "
                "Clique novamente para remover o filtro do Canal."
            ),
        )
else:
    # Sem card principal selecionado, mantém exatamente a visão atual.
    st.session_state.canal_card_selecionado = None

if card_ativo == "d0":
    tabela_filtrada = filtrado[filtrado["Pedido Atendido"] & (filtrado["Dias para Atendimento"] == 0)].copy()
elif card_ativo == "d1":
    tabela_filtrada = filtrado[filtrado["Pedido Atendido"] & (filtrado["Dias para Atendimento"] == 1)].copy()
elif card_ativo == "d2":
    tabela_filtrada = filtrado[filtrado["Pedido Atendido"] & (filtrado["Dias para Atendimento"] == 2)].copy()
elif card_ativo == "acima_d2":
    tabela_filtrada = filtrado[filtrado["Pedido Atendido"] & (filtrado["Dias para Atendimento"] > 2)].copy()
elif card_ativo == "em_atendimento":
    tabela_filtrada = filtrado[filtrado["Pedido em Atendimento"]].copy()
elif card_ativo == "no_prazo":
    tabela_filtrada = filtrado[filtrado["No Prazo"]].copy()
elif card_ativo == "em_atraso":
    tabela_filtrada = filtrado[filtrado["Em Atraso"]].copy()
else:
    tabela_filtrada = filtrado.copy()

canal_card_ativo = st.session_state.canal_card_selecionado
if card_ativo and canal_card_ativo:
    tabela_filtrada = tabela_filtrada[
        tabela_filtrada["Canal"].astype(str).str.strip().str.casefold()
        == canal_card_ativo.casefold()
    ]

st.divider()
titulo_ativo = next((titulo for chave, titulo, _ in cards if chave == card_ativo), "Todos os pedidos")
sufixo_canal = f" | {canal_card_ativo}" if canal_card_ativo else ""
st.subheader(f"Detalhamento dos pedidos — {titulo_ativo}{sufixo_canal}")
if card_ativo:
    if canal_card_ativo:
        st.caption(
            "O card principal e o card de Canal destacados estão filtrando a tabela. "
            "Clique novamente no card do Canal para exibir todos os canais."
        )
    else:
        st.caption("O card destacado está filtrando a tabela. Clique novamente no mesmo card para exibir todos os pedidos.")

ordem = ["No Prazo", "Em Atraso", "Faixa do Indicador", "Dias Úteis em Aberto", "Dias para Atendimento"]
colunas_exibicao = [c for c in ["Doc. SD", "Denominação", "Cliente", "Canal", "Org. vendas", "Reg.", "Local", "Data ped.", "Data atend.", "Data exped.", "Nome", "Localidade", "CEP", "Data SIAKI", "Dif. Dias", "Situação"] if c in tabela_filtrada.columns] + ordem
if c_status_sap is not None:
    colunas_exibicao.append(c_status_sap)
resultado = tabela_filtrada[colunas_exibicao].sort_values(["Em Atraso", "Dias Úteis em Aberto"], ascending=[False, False])

if c_status_sap is not None and c_status_sap != "Status SAP":
    resultado = resultado.rename(columns={c_status_sap: "Status SAP"})

st.dataframe(
    resultado,
    use_container_width=True,
    hide_index=True,
    column_config={
        "Data ped.": st.column_config.DateColumn(format="DD/MM/YYYY"),
        "Data atend.": st.column_config.DateColumn(format="DD/MM/YYYY"),
        "Data exped.": st.column_config.DateColumn(format="DD/MM/YYYY"),
        "Data SIAKI": st.column_config.DateColumn(format="DD/MM/YYYY"),
        "No Prazo": st.column_config.CheckboxColumn(),
        "Em Atraso": st.column_config.CheckboxColumn(),
    },
)

st.download_button(
    "⬇️ Extrair dados filtrados em Excel",
    data=excel_para_download(resultado),
    file_name=f"Indicador_OVs_{pd.Timestamp.today():%Y%m%d_%H%M}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=True,
)

# Resumo do mesmo recorte exibido no detalhamento da Visão Diária.
st.subheader("Status SAP x Status Siaki")
if tabela_filtrada.empty:
    st.info("Nenhuma OV encontrada para os filtros selecionados.")
elif c_status_sap is None:
    st.warning(
        'A coluna "Status SAP" não foi encontrada na base Parquet. '
        'Inclua o campo com o status do SAP para exibir o cruzamento.'
    )
else:
    c_doc_status = localizar_coluna(tabela_filtrada.columns, ["Doc. SD", "Documento SD", "OV"])
    dados_status = tabela_filtrada[[c_doc_status, c_situacao_filtro, c_status_sap]].copy()
    dados_status.columns = ["OV", "Situação (Siaki)", "Status SAP"]
    for coluna_status in ["Situação (Siaki)", "Status SAP"]:
        dados_status[coluna_status] = (
            dados_status[coluna_status].astype("string").str.strip()
            .replace("", pd.NA).fillna("Não informado")
        )
    resumo_status = (
        dados_status.groupby(["Situação (Siaki)", "Status SAP"], sort=True, observed=True)["OV"]
        .nunique()
        .reset_index(name="Quantidade de OVs")
    )
    total_status = f'{dados_status["OV"].nunique():,}'.replace(",", ".")
    st.caption(
        f"**Total geral: {total_status} OVs únicas.** "
        "O resumo acompanha os filtros e os cards ativos do detalhamento."
    )
    st.dataframe(
        resumo_status,
        use_container_width=True,
        hide_index=True,
        height=min(460, 38 + 35 * len(resumo_status)),
        column_config={
            "Situação (Siaki)": st.column_config.TextColumn(width="medium"),
            "Status SAP": st.column_config.TextColumn(width="large"),
            "Quantidade de OVs": st.column_config.NumberColumn(format="%d"),
        },
    )
    st.download_button(
        "⬇️ Extrair dados filtrados em Excel",
        data=excel_para_download(resumo_status),
        file_name=f"Status_SAP_x_Status_Siaki_{pd.Timestamp.today():%Y%m%d_%H%M}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
        key="download_status_sap_x_siaki",
    )

with st.expander("Regras utilizadas no indicador"):
    st.markdown("""
- **SLA D+0:** pedido com data de atendimento preenchida no mesmo dia do pedido, com 0 dia em `Dif. Dias`.
- **Atendido em D+1:** pedido com data de atendimento preenchida e 1 dia em `Dif. Dias`.
- **Atendido em D+2:** pedido com data de atendimento preenchida e 2 dias em `Dif. Dias`.
- **Atendido acima de D+2:** pedido com data de atendimento preenchida e mais de 2 dias em `Dif. Dias`.
- **Em atendimento:** pedido sem data de atendimento preenchida.
- **No Prazo:** pedido ainda em atendimento que permanece em D+0 ou D+1 na data atual.
- **Em atraso:** pedido em atendimento com mais de D+1, calculado da data do pedido até a data atual.
- O cálculo considera **dias úteis (segunda a sexta-feira)**. Para pedidos atendidos, a classificação dos SLAs segue a coluna `Dif. Dias` da base.
""")
