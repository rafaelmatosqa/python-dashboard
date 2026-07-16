from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Final

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st


META: Final[int] = 500
DATA_ENTREGA: Final[pd.Timestamp] = pd.Timestamp("2026-12-30")
ARQUIVO_DADOS_PADRAO: Final[Path] = Path("dados_automacao.xlsx")
ARQUIVO_HTML: Final[Path] = Path("dashboard_automacao.html")

STATUS_VALIDOS: Final[list[str]] = [
    "ENTREGUE",
    "EM ANDAMENTO",
    "REFINAMENTO",
    "PENDENTE REFINAMENTO",
    "NÃO INICIADO",
]

CORES_STATUS: Final[dict[str, str]] = {
    "ENTREGUE": "#2E7D32",
    "EM ANDAMENTO": "#1565C0",
    "REFINAMENTO": "#6A1B9A",
    "PENDENTE REFINAMENTO": "#ED6C02",
    "NÃO INICIADO": "#757575",
}

COR_PRIMARIA: Final[str] = "#0F4C81"
COR_SECUNDARIA: Final[str] = "#4F6B8A"
COR_FUNDO: Final[str] = "#F4F6F9"
COR_TEXTO: Final[str] = "#1F2937"
COR_BORDA: Final[str] = "#D9E1EA"


st.set_page_config(
    page_title="Projeto de Automação de Testes",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)


def aplicar_estilo() -> None:
    st.markdown(
        f"""
        <style>
            .stApp {{
                background-color: {COR_FUNDO};
                color: {COR_TEXTO};
            }}

            [data-testid="stHeader"] {{
                background: rgba(0, 0, 0, 0);
            }}

            [data-testid="stSidebar"] {{
                background-color: #FFFFFF;
                border-right: 1px solid {COR_BORDA};
            }}

            .dashboard-header {{
                background: linear-gradient(90deg, #FFFFFF 0%, #F8FAFC 100%);
                border: 1px solid {COR_BORDA};
                border-radius: 16px;
                padding: 24px 28px;
                margin-bottom: 18px;
                box-shadow: 0 3px 12px rgba(15, 76, 129, 0.06);
            }}

            .dashboard-title {{
                color: {COR_TEXTO};
                font-size: 2rem;
                font-weight: 700;
                margin: 0;
            }}

            .dashboard-subtitle {{
                color: {COR_SECUNDARIA};
                font-size: 1rem;
                margin-top: 6px;
            }}

            [data-testid="stMetric"] {{
                background-color: #FFFFFF;
                border: 1px solid {COR_BORDA};
                border-radius: 14px;
                padding: 18px 16px;
                box-shadow: 0 3px 10px rgba(15, 76, 129, 0.05);
            }}

            [data-testid="stMetricLabel"] {{
                color: {COR_SECUNDARIA};
            }}

            [data-testid="stMetricValue"] {{
                color: {COR_TEXTO};
                font-weight: 700;
            }}

            .section-card {{
                background-color: #FFFFFF;
                border: 1px solid {COR_BORDA};
                border-radius: 14px;
                padding: 14px;
                box-shadow: 0 3px 10px rgba(15, 76, 129, 0.05);
                margin-bottom: 16px;
            }}

            .health-card {{
                background-color: #FFFFFF;
                border: 1px solid {COR_BORDA};
                border-radius: 14px;
                padding: 18px 20px;
                margin: 6px 0 18px 0;
            }}

            .health-title {{
                font-size: 0.9rem;
                color: {COR_SECUNDARIA};
                margin-bottom: 6px;
            }}

            .health-value {{
                font-size: 1.3rem;
                font-weight: 700;
                color: {COR_TEXTO};
            }}

            div[data-testid="stDataFrame"] {{
                background-color: #FFFFFF;
                border: 1px solid {COR_BORDA};
                border-radius: 14px;
                padding: 8px;
            }}

            .stDownloadButton > button {{
                background-color: {COR_PRIMARIA};
                color: #FFFFFF;
                border: none;
                border-radius: 10px;
                padding: 0.65rem 1rem;
                font-weight: 600;
            }}

            .stDownloadButton > button:hover {{
                background-color: #0B3C66;
                color: #FFFFFF;
            }}

            .stButton > button {{
                border-radius: 10px;
                border: 1px solid {COR_BORDA};
            }}

            hr {{
                border: none;
                border-top: 1px solid {COR_BORDA};
            }}
        </style>
        """,
        unsafe_allow_html=True,
    )


def normalizar_coluna_texto(serie: pd.Series) -> pd.Series:
    return (
        serie.astype(str)
        .str.strip()
        .str.replace(r"\s+", " ", regex=True)
    )


def carregar_dados(arquivo) -> pd.DataFrame:
    try:
        if hasattr(arquivo, "name") and str(arquivo.name).lower().endswith(".csv"):
            df = pd.read_csv(arquivo)
        else:
            df = pd.read_excel(arquivo)
    except Exception as exc:
        raise ValueError(f"Não foi possível ler o arquivo: {exc}") from exc

    df.columns = (
        pd.Index(df.columns)
        .astype(str)
        .str.strip()
        .str.lower()
    )

    colunas_obrigatorias = {"componente", "id_teste", "status"}
    ausentes = colunas_obrigatorias.difference(df.columns)

    if ausentes:
        raise ValueError(
            "Colunas obrigatórias ausentes: "
            + ", ".join(sorted(ausentes))
        )

    df = df[["componente", "id_teste", "status"]].copy()
    df["componente"] = normalizar_coluna_texto(df["componente"])
    df["id_teste"] = normalizar_coluna_texto(df["id_teste"])
    df["status"] = normalizar_coluna_texto(df["status"]).str.upper()

    df = df.dropna(subset=["componente", "id_teste", "status"])
    df = df[df["id_teste"].ne("")]
    df = df.drop_duplicates(subset=["id_teste"], keep="first")

    return df


def calcular_metricas(df: pd.DataFrame) -> dict[str, float | int]:
    entregues = int((df["status"] == "ENTREGUE").sum())
    total_planilha = int(len(df))
    pendentes_meta = max(META - entregues, 0)
    percentual_meta = min((entregues / META) * 100, 100) if META else 0

    hoje = pd.Timestamp.today().normalize()
    dias_restantes = max((DATA_ENTREGA - hoje).days, 0)
    casos_dia = pendentes_meta / dias_restantes if dias_restantes > 0 else 0

    return {
        "total_planilha": total_planilha,
        "entregues": entregues,
        "pendentes_meta": pendentes_meta,
        "percentual_meta": percentual_meta,
        "dias_restantes": dias_restantes,
        "casos_dia": casos_dia,
    }


def calcular_saude(percentual_meta: float, dias_restantes: int) -> tuple[str, str]:
    hoje = pd.Timestamp.today().normalize()
    inicio_referencia = pd.Timestamp("2026-01-01")

    duracao_total = max((DATA_ENTREGA - inicio_referencia).days, 1)
    tempo_decorrido = min(max((hoje - inicio_referencia).days, 0), duracao_total)
    percentual_planejado = (tempo_decorrido / duracao_total) * 100

    diferenca = percentual_meta - percentual_planejado

    if percentual_meta >= 100:
        return "Concluído", "#2E7D32"
    if dias_restantes == 0 and percentual_meta < 100:
        return "Prazo encerrado", "#D32F2F"
    if diferenca >= -5:
        return "No prazo", "#2E7D32"
    if diferenca >= -15:
        return "Atenção", "#ED6C02"
    return "Crítico", "#D32F2F"


def criar_figura_gauge(percentual: float) -> go.Figure:
    fig = go.Figure(
        go.Indicator(
            mode="gauge+number",
            value=percentual,
            number={"suffix": "%", "font": {"size": 42, "color": COR_TEXTO}},
            title={"text": "Conclusão da meta", "font": {"size": 18}},
            gauge={
                "axis": {"range": [0, 100], "tickwidth": 1},
                "bar": {"color": COR_PRIMARIA},
                "bgcolor": "#FFFFFF",
                "borderwidth": 0,
                "steps": [
                    {"range": [0, 50], "color": "#FDECEC"},
                    {"range": [50, 80], "color": "#FFF4E5"},
                    {"range": [80, 100], "color": "#EAF5EC"},
                ],
                "threshold": {
                    "line": {"color": "#1F2937", "width": 3},
                    "thickness": 0.75,
                    "value": 100,
                },
            },
        )
    )
    fig.update_layout(
        height=330,
        margin=dict(l=35, r=35, t=60, b=30),
        paper_bgcolor="#FFFFFF",
        font=dict(color=COR_TEXTO),
    )
    return fig


def criar_figura_status(df: pd.DataFrame) -> go.Figure:
    status_count = (
        df["status"]
        .value_counts()
        .rename_axis("Status")
        .reset_index(name="Quantidade")
    )

    fig = px.pie(
        status_count,
        names="Status",
        values="Quantidade",
        hole=0.62,
        color="Status",
        color_discrete_map=CORES_STATUS,
    )
    fig.update_traces(
        textposition="outside",
        textinfo="percent+label",
        hovertemplate="<b>%{label}</b><br>Quantidade: %{value}<br>%{percent}<extra></extra>",
    )
    fig.update_layout(
        title="Distribuição por status",
        title_font_size=18,
        height=330,
        margin=dict(l=20, r=20, t=60, b=20),
        paper_bgcolor="#FFFFFF",
        showlegend=False,
        font=dict(color=COR_TEXTO),
    )
    return fig


def criar_resumo_componentes(df: pd.DataFrame) -> pd.DataFrame:
    resumo = (
        df.groupby("componente", as_index=False)
        .agg(
            total=("id_teste", "count"),
            entregues=("status", lambda s: int((s == "ENTREGUE").sum())),
            em_andamento=("status", lambda s: int((s == "EM ANDAMENTO").sum())),
            refinamento=("status", lambda s: int((s == "REFINAMENTO").sum())),
            pendente_refinamento=("status", lambda s: int((s == "PENDENTE REFINAMENTO").sum())),
            nao_iniciado=("status", lambda s: int((s == "NÃO INICIADO").sum())),
        )
    )

    resumo["percentual_concluido"] = (
        resumo["entregues"] / resumo["total"] * 100
    ).fillna(0)

    resumo["pendentes"] = resumo["total"] - resumo["entregues"]

    return resumo.sort_values(
        ["total", "percentual_concluido"],
        ascending=[False, True],
    )


def criar_figura_top_componentes(resumo: pd.DataFrame) -> go.Figure:
    top = resumo.head(10).sort_values("total", ascending=True)

    fig = px.bar(
        top,
        x="total",
        y="componente",
        orientation="h",
        text="total",
        color_discrete_sequence=[COR_PRIMARIA],
    )
    fig.update_traces(
        textposition="outside",
        hovertemplate="<b>%{y}</b><br>Total de casos: %{x}<extra></extra>",
    )
    fig.update_layout(
        title="Top 10 componentes por volume",
        title_font_size=18,
        xaxis_title="Quantidade de casos",
        yaxis_title="",
        height=430,
        margin=dict(l=20, r=40, t=60, b=40),
        template="plotly_white",
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        font=dict(color=COR_TEXTO),
    )
    fig.update_xaxes(showgrid=True, gridcolor="#E9EEF4")
    fig.update_yaxes(showgrid=False)
    return fig


def criar_figura_pareto(resumo: pd.DataFrame) -> go.Figure:
    pareto = resumo.sort_values("total", ascending=False).copy()
    pareto["percentual_acumulado"] = (
        pareto["total"].cumsum() / pareto["total"].sum() * 100
    )

    fig = go.Figure()
    fig.add_bar(
        x=pareto["componente"],
        y=pareto["total"],
        name="Casos",
        marker_color=COR_PRIMARIA,
        hovertemplate="<b>%{x}</b><br>Casos: %{y}<extra></extra>",
    )
    fig.add_trace(
        go.Scatter(
            x=pareto["componente"],
            y=pareto["percentual_acumulado"],
            name="% acumulado",
            mode="lines+markers",
            yaxis="y2",
            line=dict(color="#ED6C02", width=3),
            marker=dict(size=7),
            hovertemplate="<b>%{x}</b><br>Acumulado: %{y:.1f}%<extra></extra>",
        )
    )
    fig.add_hline(
        y=80,
        line_dash="dash",
        line_color="#757575",
        annotation_text="80%",
        yref="y2",
    )
    fig.update_layout(
        title="Pareto de volume por componente",
        title_font_size=18,
        height=430,
        margin=dict(l=30, r=50, t=60, b=80),
        template="plotly_white",
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        font=dict(color=COR_TEXTO),
        xaxis=dict(title="", tickangle=-35),
        yaxis=dict(title="Quantidade de casos", gridcolor="#E9EEF4"),
        yaxis2=dict(
            title="% acumulado",
            overlaying="y",
            side="right",
            range=[0, 105],
            ticksuffix="%",
            showgrid=False,
        ),
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.02,
            xanchor="right",
            x=1,
        ),
    )
    return fig


def criar_figura_volume_conclusao(resumo: pd.DataFrame) -> go.Figure:
    dados = resumo.sort_values("total", ascending=True).tail(15)

    fig = go.Figure()
    fig.add_bar(
        y=dados["componente"],
        x=dados["total"],
        orientation="h",
        name="Total",
        marker_color="#C7D5E5",
        hovertemplate="<b>%{y}</b><br>Total: %{x}<extra></extra>",
    )
    fig.add_bar(
        y=dados["componente"],
        x=dados["entregues"],
        orientation="h",
        name="Entregues",
        marker_color="#2E7D32",
        hovertemplate="<b>%{y}</b><br>Entregues: %{x}<extra></extra>",
    )
    fig.update_layout(
        title="Volume total x entregues por componente",
        title_font_size=18,
        barmode="overlay",
        height=500,
        margin=dict(l=20, r=30, t=60, b=40),
        template="plotly_white",
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        font=dict(color=COR_TEXTO),
        xaxis_title="Quantidade de casos",
        yaxis_title="",
        legend=dict(orientation="h", y=1.02, x=1, xanchor="right"),
    )
    fig.update_xaxes(showgrid=True, gridcolor="#E9EEF4")
    return fig


def gerar_html_dashboard(
    metricas: dict[str, float | int],
    saude: str,
    cor_saude: str,
    fig_gauge: go.Figure,
    fig_status: go.Figure,
    fig_top: go.Figure,
    fig_pareto: go.Figure,
    fig_volume: go.Figure,
    resumo: pd.DataFrame,
    dados_filtrados: pd.DataFrame,
) -> str:
    data_geracao = datetime.now().strftime("%d/%m/%Y %H:%M")

    html_resumo = resumo.copy()
    html_resumo["percentual_concluido"] = html_resumo["percentual_concluido"].map(
        lambda valor: f"{valor:.1f}%"
    )

    tabela_resumo = html_resumo.to_html(
        index=False,
        border=0,
        classes="data-table",
    )

    tabela_detalhes = dados_filtrados.head(1000).to_html(
        index=False,
        border=0,
        classes="data-table",
    )

    return f"""
<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <title>Projeto de Automação de Testes</title>
    <style>
        :root {{
            --primary: {COR_PRIMARIA};
            --background: {COR_FUNDO};
            --text: {COR_TEXTO};
            --muted: {COR_SECUNDARIA};
            --border: {COR_BORDA};
        }}

        * {{ box-sizing: border-box; }}

        body {{
            margin: 0;
            font-family: Arial, Helvetica, sans-serif;
            background: var(--background);
            color: var(--text);
        }}

        .container {{
            width: min(1500px, 96%);
            margin: 24px auto 40px;
        }}

        .header {{
            background: linear-gradient(90deg, #FFFFFF 0%, #F8FAFC 100%);
            border: 1px solid var(--border);
            border-radius: 16px;
            padding: 26px 30px;
            box-shadow: 0 3px 12px rgba(15, 76, 129, 0.06);
        }}

        .header h1 {{
            margin: 0;
            font-size: 30px;
        }}

        .header p {{
            margin: 8px 0 0;
            color: var(--muted);
        }}

        .kpi-grid {{
            display: grid;
            grid-template-columns: repeat(6, minmax(150px, 1fr));
            gap: 14px;
            margin-top: 18px;
        }}

        .kpi {{
            background: #FFFFFF;
            border: 1px solid var(--border);
            border-radius: 14px;
            padding: 18px;
            box-shadow: 0 3px 10px rgba(15, 76, 129, 0.05);
        }}

        .kpi-label {{
            color: var(--muted);
            font-size: 13px;
            margin-bottom: 8px;
        }}

        .kpi-value {{
            font-size: 26px;
            font-weight: 700;
        }}

        .health {{
            margin-top: 14px;
            border-left: 5px solid {cor_saude};
        }}

        .grid-2 {{
            display: grid;
            grid-template-columns: repeat(2, minmax(0, 1fr));
            gap: 16px;
            margin-top: 16px;
        }}

        .card {{
            background: #FFFFFF;
            border: 1px solid var(--border);
            border-radius: 14px;
            padding: 12px;
            box-shadow: 0 3px 10px rgba(15, 76, 129, 0.05);
            overflow-x: auto;
        }}

        .card h2 {{
            margin: 8px 10px 14px;
            font-size: 19px;
        }}

        .full {{
            margin-top: 16px;
        }}

        .data-table {{
            width: 100%;
            border-collapse: collapse;
            font-size: 13px;
        }}

        .data-table th {{
            background: #EAF0F6;
            color: var(--text);
            text-align: left;
            padding: 10px;
            border-bottom: 1px solid var(--border);
            white-space: nowrap;
        }}

        .data-table td {{
            padding: 9px 10px;
            border-bottom: 1px solid #EDF1F5;
            white-space: nowrap;
        }}

        .footer {{
            margin-top: 18px;
            color: var(--muted);
            font-size: 12px;
            text-align: right;
        }}

        @media (max-width: 1100px) {{
            .kpi-grid {{
                grid-template-columns: repeat(3, 1fr);
            }}
            .grid-2 {{
                grid-template-columns: 1fr;
            }}
        }}

        @media (max-width: 650px) {{
            .kpi-grid {{
                grid-template-columns: repeat(2, 1fr);
            }}
        }}
    </style>
</head>
<body>
    <main class="container">
        <section class="header">
            <h1>Projeto de Automação de Testes</h1>
            <p>Meta: {META} casos automatizados até {DATA_ENTREGA.strftime("%d/%m/%Y")}</p>
        </section>

        <section class="kpi-grid">
            <div class="kpi">
                <div class="kpi-label">Meta</div>
                <div class="kpi-value">{META}</div>
            </div>
            <div class="kpi">
                <div class="kpi-label">Total na planilha</div>
                <div class="kpi-value">{metricas["total_planilha"]}</div>
            </div>
            <div class="kpi">
                <div class="kpi-label">Entregues</div>
                <div class="kpi-value">{metricas["entregues"]}</div>
            </div>
            <div class="kpi">
                <div class="kpi-label">% concluído</div>
                <div class="kpi-value">{metricas["percentual_meta"]:.1f}%</div>
            </div>
            <div class="kpi">
                <div class="kpi-label">Pendentes para meta</div>
                <div class="kpi-value">{metricas["pendentes_meta"]}</div>
            </div>
            <div class="kpi">
                <div class="kpi-label">Casos por dia</div>
                <div class="kpi-value">{metricas["casos_dia"]:.1f}</div>
            </div>
            <div class="kpi health">
                <div class="kpi-label">Saúde do projeto</div>
                <div class="kpi-value" style="color:{cor_saude};">{saude}</div>
            </div>
        </section>

        <section class="grid-2">
            <div class="card">{fig_gauge.to_html(full_html=False, include_plotlyjs="cdn")}</div>
            <div class="card">{fig_status.to_html(full_html=False, include_plotlyjs=False)}</div>
        </section>

        <section class="grid-2">
            <div class="card">{fig_top.to_html(full_html=False, include_plotlyjs=False)}</div>
            <div class="card">{fig_pareto.to_html(full_html=False, include_plotlyjs=False)}</div>
        </section>

        <section class="card full">
            {fig_volume.to_html(full_html=False, include_plotlyjs=False)}
        </section>

        <section class="card full">
            <h2>Resumo por componente</h2>
            {tabela_resumo}
        </section>

        <section class="card full">
            <h2>Dados detalhados</h2>
            {tabela_detalhes}
        </section>

        <div class="footer">
            Gerado automaticamente em {data_geracao}.
        </div>
    </main>
</body>
</html>
"""


def formatar_tabela_resumo(resumo: pd.DataFrame):
    exibicao = resumo.rename(
        columns={
            "componente": "Componente",
            "total": "Total",
            "entregues": "Entregues",
            "em_andamento": "Em andamento",
            "refinamento": "Refinamento",
            "pendente_refinamento": "Pendente refinamento",
            "nao_iniciado": "Não iniciado",
            "percentual_concluido": "% concluído",
            "pendentes": "Pendentes"
        }
    )

    exibicao["% concluído"] = (
        exibicao["% concluído"]
        .round(1)
        .astype(str)
        + "%"
    )

    return exibicao


def main() -> None:
    aplicar_estilo()

    st.markdown(
        f"""
        <div class="dashboard-header">
            <div class="dashboard-title">Projeto de Automação de Testes</div>
            <div class="dashboard-subtitle">
                Meta: {META} casos automatizados até {DATA_ENTREGA.strftime("%d/%m/%Y")}
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.sidebar.header("Dados e filtros")

    arquivo_upload = st.sidebar.file_uploader(
        "Carregar planilha",
        type=["xlsx", "xls", "csv"],
        help="A planilha deve conter as colunas: componente, id_teste e status.",
    )

    origem_dados = arquivo_upload

    if origem_dados is None:
        if ARQUIVO_DADOS_PADRAO.exists():
            origem_dados = ARQUIVO_DADOS_PADRAO
            st.sidebar.success(f"Arquivo carregado: {ARQUIVO_DADOS_PADRAO.name}")
        else:
            st.warning(
                "Envie uma planilha na barra lateral ou coloque o arquivo "
                "'dados_automacao.xlsx' na mesma pasta do app.py."
            )
            st.stop()

    try:
        df_original = carregar_dados(origem_dados)
    except ValueError as exc:
        st.error(str(exc))
        st.stop()

    status_desconhecidos = sorted(
        set(df_original["status"].unique()) - set(STATUS_VALIDOS)
    )
    if status_desconhecidos:
        st.sidebar.warning(
            "Status fora do padrão encontrados: "
            + ", ".join(status_desconhecidos)
        )

    componentes_disponiveis = sorted(df_original["componente"].dropna().unique())
    status_disponiveis = sorted(df_original["status"].dropna().unique())

    componentes_selecionados = st.sidebar.multiselect(
        "Componentes",
        options=componentes_disponiveis,
        default=componentes_disponiveis,
    )

    status_selecionados = st.sidebar.multiselect(
        "Status",
        options=status_disponiveis,
        default=status_disponiveis,
    )

    texto_busca = st.sidebar.text_input(
        "Buscar ID do caso",
        placeholder="Ex.: CT-0001",
    ).strip()

    df = df_original[
        df_original["componente"].isin(componentes_selecionados)
        & df_original["status"].isin(status_selecionados)
    ].copy()

    if texto_busca:
        df = df[
            df["id_teste"].str.contains(
                texto_busca,
                case=False,
                na=False,
                regex=False,
            )
        ]

    if df.empty:
        st.warning("Nenhum registro encontrado para os filtros selecionados.")
        st.stop()

    metricas = calcular_metricas(df)
    saude, cor_saude = calcular_saude(
        float(metricas["percentual_meta"]),
        int(metricas["dias_restantes"]),
    )

    col1, col2, col3, col4, col5, col6 = st.columns(6)
    col1.metric("Meta", META)
    col2.metric("Total na planilha", int(metricas["total_planilha"]))
    col3.metric("Entregues", int(metricas["entregues"]))
    col4.metric("% concluído", f'{metricas["percentual_meta"]:.1f}%')
    col5.metric("Pendentes para meta", int(metricas["pendentes_meta"]))
    col6.metric("Casos por dia", f'{metricas["casos_dia"]:.1f}')

    st.markdown(
        f"""
        <div class="health-card">
            <div class="health-title">Saúde do projeto</div>
            <div class="health-value" style="color:{cor_saude};">{saude}</div>
            <div style="color:{COR_SECUNDARIA}; margin-top:6px;">
                Dias restantes: {int(metricas["dias_restantes"])}
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    fig_gauge = criar_figura_gauge(float(metricas["percentual_meta"]))
    fig_status = criar_figura_status(df)
    resumo = criar_resumo_componentes(df)
    fig_top = criar_figura_top_componentes(resumo)
    fig_pareto = criar_figura_pareto(resumo)
    fig_volume = criar_figura_volume_conclusao(resumo)

    grafico1, grafico2 = st.columns(2)
    with grafico1:
        st.plotly_chart(fig_gauge, use_container_width=True)
    with grafico2:
        st.plotly_chart(fig_status, use_container_width=True)

    grafico3, grafico4 = st.columns(2)
    with grafico3:
        st.plotly_chart(fig_top, use_container_width=True)
    with grafico4:
        st.plotly_chart(fig_pareto, use_container_width=True)

    st.plotly_chart(fig_volume, use_container_width=True)

    st.subheader("Resumo por componente")
    st.dataframe(
        formatar_tabela_resumo(resumo),
        use_container_width=True,
        hide_index=True,
    )

    st.subheader("Dados detalhados")
    st.dataframe(
        df.sort_values(["componente", "id_teste"]),
        use_container_width=True,
        hide_index=True,
    )

    html = gerar_html_dashboard(
        metricas=metricas,
        saude=saude,
        cor_saude=cor_saude,
        fig_gauge=fig_gauge,
        fig_status=fig_status,
        fig_top=fig_top,
        fig_pareto=fig_pareto,
        fig_volume=fig_volume,
        resumo=resumo,
        dados_filtrados=df,
    )

    try:
        ARQUIVO_HTML.write_text(html, encoding="utf-8")
        st.sidebar.success(
            f"HTML atualizado automaticamente: {ARQUIVO_HTML.name}"
        )
    except OSError as exc:
        st.sidebar.error(f"Não foi possível salvar o HTML: {exc}")

    st.sidebar.download_button(
        label="Baixar dashboard HTML",
        data=html.encode("utf-8"),
        file_name=ARQUIVO_HTML.name,
        mime="text/html",
        use_container_width=True,
    )

    csv_detalhado = df.to_csv(index=False).encode("utf-8-sig")
    st.sidebar.download_button(
        label="Baixar dados filtrados CSV",
        data=csv_detalhado,
        file_name="dados_filtrados.csv",
        mime="text/csv",
        use_container_width=True,
    )

    st.caption(
        "O arquivo HTML é regenerado automaticamente sempre que o dashboard "
        "é carregado ou quando os filtros são alterados."
    )


if __name__ == "__main__":
    main()
