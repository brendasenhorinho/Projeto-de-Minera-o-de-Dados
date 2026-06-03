from pathlib import Path
from zipfile import ZipFile
import sqlite3

import pandas as pd
import plotly.express as px
import requests
import streamlit as st


APP_DIR = Path(__file__).parent
DATA_DIR = APP_DIR / "data"
RAW_DIR = DATA_DIR / "raw"
PROCESSED_DIR = DATA_DIR / "processed"
DB_PATH = DATA_DIR / "online_retail.db"
ZIP_PATH = RAW_DIR / "online_retail.zip"
XLSX_PATH = RAW_DIR / "Online Retail.xlsx"
PROCESSED_PATH = PROCESSED_DIR / "online_retail_tratada.parquet"

DATA_URL = "https://archive.ics.uci.edu/static/public/352/online+retail.zip"
PAPEL = "#d7c39b"
PAPEL_CLARO = "#eadbb8"
TINTA = "#3a2b22"
VERMELHO = "#7a211c"
VERMELHO_ESCURO = "#4a1412"
VERDE = "#2f4b34"
COLUNAS_PT = {
    "invoice_no": "pedido",
    "stock_code": "código_produto",
    "description": "descrição",
    "quantity": "quantidade",
    "invoice_date": "data_pedido",
    "unit_price": "preço_unitário",
    "customer_id": "cliente_id",
    "country": "país",
    "total_value": "valor_total",
    "year_month": "ano_mês",
    "date": "data",
    "pedidos": "pedidos",
    "receita": "receita",
}


st.set_page_config(
    page_title="Portfólio | Mineração de Dados",
    layout="wide",
)


def aplicar_estilo() -> None:
    st.markdown(
        f"""
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Courier+Prime:wght@400;700&family=Roboto+Slab:wght@500;700&display=swap');

        :root {{
            --papel: {PAPEL};
            --papel-claro: {PAPEL_CLARO};
            --tinta: {TINTA};
            --vermelho: {VERMELHO};
            --vermelho-escuro: {VERMELHO_ESCURO};
            --verde: {VERDE};
        }}

        .stApp {{
            color: var(--tinta);
            background:
                linear-gradient(rgba(54, 42, 30, 0.16), rgba(54, 42, 30, 0.16)),
                repeating-linear-gradient(0deg, rgba(33, 27, 23, 0.035) 0 1px, transparent 1px 14px),
                var(--papel);
            font-family: "Courier Prime", "Courier New", monospace;
        }}

        [data-testid="stAppViewContainer"] > .main {{
            background: transparent;
        }}

        [data-testid="stHeader"] {{
            background: rgba(215, 195, 155, 0.86);
            border-bottom: 2px solid rgba(58, 43, 34, 0.36);
        }}

        [data-testid="stToolbar"],
        [data-testid="stDecoration"],
        [data-testid="stStatusWidget"] {{
            color: var(--tinta);
            background: transparent;
        }}

        #MainMenu,
        [data-testid="stMainMenu"],
        [data-testid="stMainMenuPopover"] {{
            display: none !important;
        }}

        [data-testid="stToolbar"] button,
        [data-testid="stHeader"] button {{
            background: transparent !important;
            border: 0 !important;
            box-shadow: none !important;
            color: var(--tinta) !important;
        }}

        [data-testid="stToolbar"] svg,
        [data-testid="stToolbar"] svg path,
        [data-testid="stHeader"] svg,
        [data-testid="stHeader"] svg path {{
            fill: var(--tinta) !important;
            color: var(--tinta) !important;
        }}

        .main .block-container {{
            max-width: 1180px;
            padding-top: 1.4rem;
            padding-bottom: 3rem;
        }}

        [data-testid="stSidebar"] {{
            background:
                linear-gradient(rgba(33, 27, 23, 0.09), rgba(33, 27, 23, 0.09)),
                var(--papel-claro);
            border-right: 5px solid var(--vermelho-escuro);
        }}

        [data-testid="stSidebar"] h2,
        [data-testid="stSidebar"] label {{
            color: var(--vermelho-escuro) !important;
            font-weight: 700;
            letter-spacing: 0;
            text-transform: uppercase;
        }}

        h1, h2, h3, .stTabs [data-baseweb="tab"] {{
            font-family: "Roboto Slab", Georgia, serif;
            color: var(--tinta);
            letter-spacing: 0;
        }}

        h1 {{
            margin-bottom: 0.15rem;
            padding-bottom: 0.35rem;
            border-bottom: 4px double var(--tinta);
            text-transform: uppercase;
        }}

        h2, h3 {{
            border-left: 8px solid var(--vermelho);
            padding-left: 0.65rem;
        }}

        [data-testid="stCaptionContainer"] {{
            color: var(--vermelho-escuro);
            font-weight: 700;
            text-transform: uppercase;
        }}

        .bureau-hero {{
            position: relative;
            margin: 0.2rem 0 1rem;
            padding: 0.9rem 1rem;
            border: 3px solid var(--tinta);
            background:
                linear-gradient(135deg, rgba(122, 33, 28, 0.13), transparent 42%),
                rgba(234, 219, 184, 0.72);
            box-shadow: 6px 6px 0 rgba(33, 27, 23, 0.26);
        }}

        .bureau-kicker {{
            color: var(--vermelho-escuro);
            font-weight: 700;
            text-transform: uppercase;
        }}

        .stTabs [data-baseweb="tab-list"] {{
            gap: 0.35rem;
            border-bottom: 3px solid var(--tinta);
        }}

        .stTabs [data-baseweb="tab"] {{
            height: 42px;
            background: rgba(234, 219, 184, 0.72);
            border: 2px solid var(--tinta);
            border-bottom: 0;
            border-radius: 0;
            color: var(--tinta);
        }}

        .stTabs [aria-selected="true"] {{
            background: var(--vermelho);
            color: var(--papel-claro) !important;
        }}

        [data-testid="stMetric"] {{
            background: rgba(234, 219, 184, 0.82);
            border: 3px solid var(--tinta);
            border-radius: 0;
            padding: 0.85rem 0.95rem;
            box-shadow: 4px 4px 0 rgba(33, 27, 23, 0.22);
        }}

        [data-testid="stMetricLabel"] {{
            color: var(--vermelho-escuro);
            font-weight: 700;
            text-transform: uppercase;
        }}

        [data-testid="stMetricValue"] {{
            color: var(--tinta);
            font-family: "Roboto Slab", Georgia, serif;
        }}

        div[data-testid="stPlotlyChart"],
        [data-testid="stDataFrame"],
        textarea,
        input,
        [data-baseweb="select"] > div {{
            border-radius: 0 !important;
        }}

        div[data-testid="stPlotlyChart"],
        [data-testid="stDataFrame"] {{
            border: 3px solid var(--tinta);
            background: rgba(234, 219, 184, 0.64);
            box-shadow: 4px 4px 0 rgba(33, 27, 23, 0.2);
        }}

        .stButton > button {{
            background: var(--vermelho);
            color: var(--papel-claro);
            border: 3px solid var(--tinta);
            border-radius: 0;
            font-family: "Roboto Slab", Georgia, serif;
            font-weight: 700;
            text-transform: uppercase;
            box-shadow: 3px 3px 0 rgba(33, 27, 23, 0.28);
        }}

        .stButton > button:hover {{
            background: var(--vermelho-escuro);
            color: var(--papel-claro);
            border-color: var(--tinta);
        }}

        textarea,
        input {{
            background: #f1e6c8 !important;
            color: var(--tinta) !important;
            border: 2px solid var(--tinta) !important;
            font-family: "Courier Prime", "Courier New", monospace !important;
        }}

        [data-baseweb="select"] > div,
        [data-baseweb="popover"],
        [data-baseweb="menu"],
        [data-baseweb="calendar"],
        [data-baseweb="input"] {{
            background: #f1e6c8 !important;
            color: var(--tinta) !important;
            border-color: rgba(58, 43, 34, 0.72) !important;
        }}

        [data-baseweb="popover"] {{
            box-shadow: 5px 5px 0 rgba(58, 43, 34, 0.22) !important;
        }}

        [data-baseweb="popover"] > div,
        [data-baseweb="menu"],
        [role="listbox"],
        [role="option"] {{
            background: #e4d2a9 !important;
            color: var(--tinta) !important;
        }}

        [role="option"]:hover,
        [role="option"][aria-selected="true"],
        [role="option"][aria-current="true"] {{
            background: #cdb98d !important;
            color: var(--tinta) !important;
        }}

        [role="option"] div,
        [role="option"] span {{
            color: var(--tinta) !important;
        }}

        [data-baseweb="tag"] {{
            background: rgba(122, 33, 28, 0.16) !important;
            color: var(--vermelho-escuro) !important;
            border: 1px solid var(--vermelho);
            border-radius: 0;
            height: auto !important;
            min-height: 30px !important;
            margin: 2px 4px 2px 0 !important;
            padding: 0 6px !important;
            align-items: center !important;
        }}

        [data-baseweb="tag"] span {{
            color: var(--vermelho-escuro) !important;
            line-height: 1.2 !important;
            white-space: nowrap !important;
        }}

        [data-baseweb="tag"] svg,
        [data-baseweb="tag"] svg path {{
            fill: var(--vermelho-escuro) !important;
            color: var(--vermelho-escuro) !important;
        }}

        [data-baseweb="select"] input {{
            min-width: 2px !important;
            width: auto !important;
            border: 0 !important;
            padding: 0 !important;
            background: transparent !important;
            box-shadow: none !important;
        }}

        [data-baseweb="select"] [role="button"] {{
            color: var(--vermelho-escuro) !important;
        }}

        [data-baseweb="select"] svg,
        [data-baseweb="select"] svg path {{
            fill: var(--tinta) !important;
            color: var(--tinta) !important;
        }}

        [data-baseweb="base-input"] {{
            background: #f1e6c8 !important;
            border: 2px solid var(--tinta) !important;
            border-radius: 0 !important;
            box-shadow: 3px 3px 0 rgba(58, 43, 34, 0.18) !important;
        }}

        [data-baseweb="base-input"] input {{
            border: 0 !important;
            outline: 0 !important;
            box-shadow: none !important;
            background: transparent !important;
        }}

        [data-baseweb="base-input"] > div {{
            border: 0 !important;
            box-shadow: none !important;
            background: transparent !important;
        }}

        .modebar {{
            background: rgba(234, 219, 184, 0.82) !important;
        }}

        .modebar-btn svg path {{
            fill: var(--tinta) !important;
        }}

        .js-plotly-plot .plotly text,
        .js-plotly-plot .xtick text,
        .js-plotly-plot .ytick text,
        .js-plotly-plot .gtitle,
        .js-plotly-plot .xtitle,
        .js-plotly-plot .ytitle {{
            fill: var(--tinta) !important;
            color: var(--tinta) !important;
        }}

        [data-testid="stTable"],
        [data-testid="stDataFrame"] div {{
            color: var(--tinta);
        }}

        .cream-table-wrap {{
            width: 100%;
            max-height: 430px;
            overflow: auto;
            border: 3px solid var(--tinta);
            background: #e8d7ad;
            box-shadow: 4px 4px 0 rgba(58, 43, 34, 0.22);
        }}

        .cream-table {{
            width: 100%;
            border-collapse: collapse;
            color: var(--tinta);
            font-family: "Courier Prime", "Courier New", monospace;
            font-size: 0.86rem;
        }}

        .cream-table thead th {{
            position: sticky;
            top: 0;
            z-index: 1;
            background: #cdb98d;
            color: var(--vermelho-escuro);
            border: 1px solid rgba(58, 43, 34, 0.42);
            padding: 0.55rem 0.65rem;
            text-align: left;
            white-space: nowrap;
        }}

        .cream-table tbody td {{
            background: #efe1bf;
            border: 1px solid rgba(58, 43, 34, 0.24);
            padding: 0.45rem 0.65rem;
            white-space: nowrap;
        }}

        .cream-table tbody tr:nth-child(even) td {{
            background: #e4d2a9;
        }}

        .cream-table tbody tr:hover td {{
            background: #d7c39b;
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )


def plotar_com_estilo(fig):
    eixo = {
        "gridcolor": "rgba(58, 43, 34, 0.22)",
        "linecolor": TINTA,
        "tickfont": {"color": TINTA},
        "title": {"font": {"color": TINTA}},
    }
    fig.update_layout(
        paper_bgcolor="rgba(234, 219, 184, 0.55)",
        plot_bgcolor="rgba(234, 219, 184, 0.36)",
        font={"family": "Courier New, monospace", "color": TINTA},
        title_font={"family": "Georgia, serif", "color": VERMELHO_ESCURO, "size": 18},
        colorway=[VERMELHO, VERDE, "#8c6a38", "#3d3a32"],
        margin={"l": 30, "r": 22, "t": 58, "b": 36},
        xaxis=eixo,
        yaxis=eixo,
        legend={"font": {"color": TINTA}},
    )
    fig.update_xaxes(tickfont_color=TINTA, title_font_color=TINTA)
    fig.update_yaxes(tickfont_color=TINTA, title_font_color=TINTA)
    return fig


@st.cache_data(show_spinner=False)
def baixar_base() -> None:
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    if XLSX_PATH.exists():
        return

    response = requests.get(DATA_URL, timeout=60)
    response.raise_for_status()
    ZIP_PATH.write_bytes(response.content)

    with ZipFile(ZIP_PATH) as arquivo_zip:
        arquivo_zip.extractall(RAW_DIR)


@st.cache_data(show_spinner="Preparando dados...")
def carregar_e_tratar_dados() -> pd.DataFrame:
    baixar_base()
    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)

    if PROCESSED_PATH.exists():
        try:
            return pd.read_parquet(PROCESSED_PATH)
        except Exception:
            PROCESSED_PATH.unlink()

    df = pd.read_excel(XLSX_PATH)
    df.columns = [
        "invoice_no",
        "stock_code",
        "description",
        "quantity",
        "invoice_date",
        "unit_price",
        "customer_id",
        "country",
    ]

    df = df.dropna(subset=["description", "customer_id"]).copy()
    df = df[(df["quantity"] > 0) & (df["unit_price"] > 0)].copy()
    df["invoice_no"] = df["invoice_no"].astype(str)
    df["stock_code"] = df["stock_code"].astype(str)
    df["description"] = df["description"].astype(str)
    df["customer_id"] = df["customer_id"].astype("int64").astype(str)
    df["invoice_date"] = pd.to_datetime(df["invoice_date"])
    df["total_value"] = df["quantity"] * df["unit_price"]
    df["year_month"] = df["invoice_date"].dt.to_period("M").astype(str)
    df["date"] = df["invoice_date"].dt.date

    df.to_parquet(PROCESSED_PATH, index=False)
    salvar_sqlite(df)
    return df


def salvar_sqlite(df: pd.DataFrame) -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    with sqlite3.connect(DB_PATH) as conn:
        df.to_sql("vendas_online", conn, if_exists="replace", index=False)


def moeda(valor: float) -> str:
    return f"GBP {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def exibir_tabela_creme(df: pd.DataFrame) -> None:
    tabela = df.rename(columns=COLUNAS_PT)
    html = tabela.to_html(index=False, classes="cream-table", border=0, escape=True)
    st.markdown(f'<div class="cream-table-wrap">{html}</div>', unsafe_allow_html=True)


def preparar_filtros(df: pd.DataFrame) -> pd.DataFrame:
    st.sidebar.header("Posto de controle")
    st.sidebar.markdown("**Ordem:** conferir origem e período antes de liberar os indicadores.")

    paises = sorted(df["country"].unique())
    paises_escolhidos = st.sidebar.multiselect(
        "País de origem",
        paises,
        default=["United Kingdom"] if "United Kingdom" in paises else paises[:1],
        key="filtro_paises",
    )

    data_min = df["invoice_date"].min().date()
    data_max = df["invoice_date"].max().date()
    intervalo = st.sidebar.date_input(
        "Período autorizado",
        value=(data_min, data_max),
        min_value=data_min,
        max_value=data_max,
        key="filtro_periodo",
    )

    if len(intervalo) == 2:
        inicio, fim = intervalo
    else:
        inicio, fim = data_min, data_max

    filtrado = df[
        (df["country"].isin(paises_escolhidos))
        & (df["invoice_date"].dt.date >= inicio)
        & (df["invoice_date"].dt.date <= fim)
    ]
    return filtrado


def exibir_vaga() -> None:
    st.subheader("Dossiê da vaga")
    st.write(
        "A vaga usada como referência foi a de Analista de Dados, com foco em "
        "coleta, tratamento, análise e estruturação de dados para apoiar a tomada "
        "de decisão e melhorar processos internos."
    )

    col1, col2 = st.columns(2)
    with col1:
        st.markdown(
            """
            **Responsabilidades da vaga**
            - Coletar, tratar e analisar dados de múltiplas fontes.
            - Desenvolver e otimizar processos de ETL/ELT.
            - Criar dashboards e relatórios gerenciais.
            - Identificar padrões, tendências e oportunidades.
            - Garantir qualidade, integridade e governança dos dados.
            """
        )
    with col2:
        st.markdown(
            """
            **Competências demonstradas neste portfólio**
            - Python com pandas para tratamento e análise.
            - SQL com SQLite para estruturação dos dados.
            - Dashboard interativo em Streamlit.
            - Análise exploratória e visualização de indicadores.
            - Comunicação de insights para decisão gerencial.
            """
        )


def exibir_kpis(df: pd.DataFrame) -> None:
    pedidos = df["invoice_no"].nunique()
    clientes = df["customer_id"].nunique()
    receita = df["total_value"].sum()
    ticket = receita / pedidos if pedidos else 0

    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Receita", moeda(receita))
    col2.metric("Pedidos", f"{pedidos:,}".replace(",", "."))
    col3.metric("Clientes", f"{clientes:,}".replace(",", "."))
    col4.metric("Ticket médio", moeda(ticket))


def exibir_graficos(df: pd.DataFrame) -> None:
    receita_mes = (
        df.groupby("year_month", as_index=False)["total_value"]
        .sum()
        .sort_values("year_month")
    )
    fig_mes = px.line(
        receita_mes,
        x="year_month",
        y="total_value",
        markers=True,
        title="Receita mensal autorizada",
        labels={"year_month": "Mês", "total_value": "Receita"},
    )
    plotar_com_estilo(fig_mes)
    fig_mes.update_traces(line_color=VERMELHO, marker_color=VERMELHO_ESCURO)
    st.plotly_chart(fig_mes, use_container_width=True)

    col1, col2 = st.columns(2)

    produtos = (
        df.groupby("description", as_index=False)
        .agg(receita=("total_value", "sum"), quantidade=("quantity", "sum"))
        .sort_values("receita", ascending=False)
        .head(10)
    )
    fig_produtos = px.bar(
        produtos.sort_values("receita"),
        x="receita",
        y="description",
        orientation="h",
        title="Top 10 mercadorias por receita",
        labels={"description": "Produto", "receita": "Receita"},
        color_discrete_sequence=[VERDE],
    )
    plotar_com_estilo(fig_produtos)
    col1.plotly_chart(fig_produtos, use_container_width=True)

    paises = (
        df.groupby("country", as_index=False)["total_value"]
        .sum()
        .sort_values("total_value", ascending=False)
        .head(10)
    )
    fig_paises = px.bar(
        paises,
        x="country",
        y="total_value",
        title="Top 10 territórios por receita",
        labels={"country": "País", "total_value": "Receita"},
        color_discrete_sequence=[VERMELHO],
    )
    plotar_com_estilo(fig_paises)
    col2.plotly_chart(fig_paises, use_container_width=True)


def exibir_sql(df: pd.DataFrame) -> None:
    st.subheader("Arquivo SQL")
    st.write(
        "Para demonstrar estruturação e consulta de dados, a base tratada também "
        "é gravada em SQLite na tabela `vendas_online`."
    )

    consulta = st.text_area(
        "Consulta",
        value=(
            "SELECT country, COUNT(DISTINCT invoice_no) AS pedidos, "
            "ROUND(SUM(total_value), 2) AS receita "
            "FROM vendas_online "
            "GROUP BY country "
            "ORDER BY receita DESC "
            "LIMIT 10;"
        ),
        height=120,
    )

    if st.button("Executar SQL"):
        salvar_sqlite(df)
        with sqlite3.connect(DB_PATH) as conn:
            resultado = pd.read_sql_query(consulta, conn)
        exibir_tabela_creme(resultado)


def exibir_insights(df: pd.DataFrame) -> None:
    receita_por_pais = df.groupby("country")["total_value"].sum().sort_values(ascending=False)
    produto_top = (
        df.groupby("description")["total_value"].sum().sort_values(ascending=False).index[0]
        if not df.empty
        else "N/A"
    )
    pais_top = receita_por_pais.index[0] if not receita_por_pais.empty else "N/A"

    st.subheader("Conclusões")
    st.markdown(
        f"""
        - O país com maior concentração de receita no recorte selecionado é **{pais_top}**.
        - O produto com maior impacto financeiro no período filtrado é **{produto_top}**.
        - A série mensal permite identificar sazonalidade, picos de venda e períodos que merecem investigação comercial.
        - A concentração por produto e país pode orientar estoque, campanhas, priorização logística e acompanhamento de clientes.
        """
    )


def main() -> None:
    aplicar_estilo()
    st.title("Departamento de Mineração de Dados")
    st.caption("Análise exploratória de vendas online com Python, SQL e Streamlit")
    st.markdown(
        """
        <div class="bureau-hero">
            <div class="bureau-kicker">Controle comercial | Setor de inteligência</div>
            <strong>Processo:</strong> auditoria de transações, clientes, mercadorias e territórios.
            O painel libera indicadores apenas após a conferência dos filtros no posto de controle.
        </div>
        """,
        unsafe_allow_html=True,
    )

    with st.spinner("Carregando base aberta Online Retail..."):
        df = carregar_e_tratar_dados()

    filtrado = preparar_filtros(df)

    abas = st.tabs(
        [
            "Dossiê",
            "Arquivo",
            "Painel",
            "SQL",
            "Conclusões",
        ]
    )

    with abas[0]:
        exibir_vaga()

    with abas[1]:
        st.subheader("Arquivo de dados")
        st.write(
            "A base Online Retail, disponibilizada pelo UCI Machine Learning "
            "Repository, contém transações de uma loja online do Reino Unido "
            "entre 2010 e 2011. Ela foi escolhida porque representa um cenário "
            "empresarial próximo ao descrito na vaga: vendas, clientes, produtos, "
            "pedidos, países e indicadores para tomada de decisão."
        )
        exibir_tabela_creme(df.head(100))
        st.write(f"Linhas após tratamento: **{len(df):,}**".replace(",", "."))

    with abas[2]:
        exibir_kpis(filtrado)
        exibir_graficos(filtrado)

    with abas[3]:
        exibir_sql(df)

    with abas[4]:
        exibir_insights(filtrado)


if __name__ == "__main__":
    main()
