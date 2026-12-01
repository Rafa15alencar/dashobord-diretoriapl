from datetime import datetime
from io import BytesIO
from pathlib import Path
from time import time_ns

import pandas as pd
import plotly.express as px
import requests
import streamlit as st


BASE_DIR = Path(__file__).resolve().parent
LOGO_PATH = BASE_DIR / "logo-paulo-lopes.jpg"
BRAND_NAVY = "#173247"
BRAND_GOLD = "#A58D51"
BRAND_PALETTE = [BRAND_GOLD, BRAND_NAVY, "#C6B783", "#7C6A43", "#526A78"]
SHEET_ID = "1raJj7FIbFLnlueNpM3xCurOvo6dXW9aAHEIPqrsOjY0"
SOURCE_SHEET_URL = (
    f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/edit"
    "?gid=285380855#gid=285380855"
)
SHEETS_XLSX_URL = (
    f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export"
)
MONTH_SHEETS = {
    "SETEMBRO": "PROPOSTAS SETEMBRO",
    "OUTUBRO": "CONTRATOS OUTUBRO",
    "NOVEMBRO": "CONTRATOS NOVEMBRO",
    "DEZEMBRO": "CONTRATOS DEZEMBRO",
}
MONTH_ORDER = list(MONTH_SHEETS)
MONTH_LABELS = {
    "SETEMBRO": "Setembro",
    "OUTUBRO": "Outubro",
    "NOVEMBRO": "Novembro",
    "DEZEMBRO": "Dezembro",
}
CONTRACT_COLUMNS = [
    "MES",
    "QTDE",
    "DATA_LEAD",
    "DATA_FECHAMENTO",
    "CLIENTE",
    "PRODUTO",
    "CAMPANHA",
    "ENTRADA",
    "QTDE_PARCELAS",
    "VALOR_PARCELA",
    "VALOR_CONTRATO",
    "ENTRADA_PAGA",
]

st.set_page_config(
    page_title="Paulo Lopes Advogados | Painel Comercial",
    page_icon="⚖️",
    layout="wide",
)


def parse_number(value: object) -> float:
    text = str(value).strip().replace("R$", "").replace("%", "").replace(" ", "")
    text = text.replace("\u00a0", "").replace("\u2212", "-")
    if not text:
        return 0.0

    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        text = text.replace(".", "").replace(",", ".")

    try:
        return float(text)
    except ValueError as error:
        raise ValueError(f"Valor numérico inválido recebido da planilha: {value!r}") from error


def read_google_workbook() -> dict[str, pd.DataFrame]:
    response = requests.get(
        SHEETS_XLSX_URL,
        params={"format": "xlsx", "cache_bust": time_ns()},
        timeout=45,
    )
    try:
        response.raise_for_status()
    except requests.HTTPError as error:
        raise requests.HTTPError(
            f"{error}\nResposta do Google Sheets: {response.text}",
            response=response,
        ) from error

    if not response.content.startswith(b"PK"):
        raise ValueError(
            "A exportação do Google Sheets não retornou um arquivo XLSX válido. "
            f"Content-Type recebido: {response.headers.get('Content-Type', '')!r}. "
            f"Resposta completa: {response.text}"
        )

    try:
        return pd.read_excel(
            BytesIO(response.content),
            sheet_name=None,
            header=None,
            dtype=str,
            keep_default_na=False,
            engine="openpyxl",
        )
    except Exception as error:
        raise ValueError(
            f"Falha ao interpretar o XLSX exportado pelo Google Sheets: "
            f"{type(error).__name__}: {error}"
        ) from error


def find_row(
    sheet: pd.DataFrame, expected_cells: dict[int, str], sheet_name: str
) -> int:
    for row_index, row in sheet.iterrows():
        if all(
            len(row) > column_index
            and str(row.iloc[column_index]).strip().casefold()
            == expected_value.casefold()
            for column_index, expected_value in expected_cells.items()
        ):
            return int(row_index)
    raise ValueError(
        f"Não foi possível localizar os cabeçalhos {expected_cells!r} "
        f"na aba {sheet_name!r}."
    )


@st.cache_data(ttl=30, show_spinner=False)
def load_google_data() -> tuple[pd.DataFrame, pd.DataFrame, str, pd.DataFrame]:
    workbook = read_google_workbook()
    required_sheets = {"RESULTADO", *MONTH_SHEETS.values()}
    missing_sheets = required_sheets.difference(workbook)
    if missing_sheets:
        raise ValueError(
            f"Abas obrigatórias ausentes no XLSX do Google Sheets: "
            f"{', '.join(sorted(missing_sheets))}. "
            f"Abas recebidas: {', '.join(workbook)}."
        )

    result = workbook["RESULTADO"]
    summary_header = find_row(
        result,
        {0: "MÊS", 1: "LEADS RECEBIDOS"},
        "RESULTADO",
    )
    target_header = find_row(
        result,
        {0: "MÊS", 5: "MÊS", 6: "META"},
        "RESULTADO",
    )
    summary_rows = result.iloc[
        summary_header + 1 : summary_header + 1 + len(MONTH_ORDER)
    ]
    target_rows = result.iloc[
        target_header + 1 : target_header + 1 + len(MONTH_ORDER)
    ]
    summary = {}
    for _, row in summary_rows.iterrows():
        month = row.iloc[0].strip().upper()
        if month not in MONTH_SHEETS:
            raise ValueError(f"Mês inesperado na aba RESULTADO: {month!r}")

        summary[month] = {
            "MES": month,
            "LEADS_RECEBIDOS": parse_number(row.iloc[1]),
            "CONTRATOS_FECHADOS": parse_number(row.iloc[2]),
            "VALOR_CONTRATOS": parse_number(row.iloc[6]),
            "ENTRADAS": parse_number(row.iloc[7]),
            "RECORRENCIA": parse_number(row.iloc[8]),
        }

    for _, row in target_rows.iterrows():
        month = row.iloc[0].strip().upper()
        if month not in summary:
            raise ValueError(f"Mês inesperado nas metas da aba RESULTADO: {month!r}")
        summary[month]["META"] = parse_number(row.iloc[6])

    if set(summary) != set(MONTH_ORDER) or any(
        "META" not in summary[month] for month in MONTH_ORDER
    ):
        raise ValueError("Não foi possível carregar todos os meses e metas do painel.")

    summary_df = pd.DataFrame([summary[month] for month in MONTH_ORDER])
    summary_df["CONVERSAO"] = summary_df.apply(
        lambda row: (
            row["CONTRATOS_FECHADOS"] / row["LEADS_RECEBIDOS"]
            if row["LEADS_RECEBIDOS"]
            else 0.0
        ),
        axis=1,
    )
    summary_df["REALIZADO_PERCENTUAL"] = summary_df.apply(
        lambda row: row["ENTRADAS"] / row["META"] if row["META"] else 0.0,
        axis=1,
    )
    summary_df["DIFERENCA_META"] = summary_df["ENTRADAS"] - summary_df["META"]

    contract_rows = []
    for month, sheet_name in MONTH_SHEETS.items():
        sheet = workbook[sheet_name]
        if sheet.shape[0] <= 8 or sheet.shape[1] <= 23:
            continue

        for _, row in sheet.iloc[8:].iterrows():
            name = row.iloc[3].strip() if len(row) > 3 else ""
            if not name:
                continue

            entry = parse_number(row.iloc[19])
            installments = parse_number(row.iloc[20])
            installment_value = parse_number(row.iloc[21])
            contract_rows.append(
                {
                    "MES": month,
                    "QTDE": row.iloc[0],
                    "DATA_LEAD": row.iloc[1],
                    "DATA_FECHAMENTO": row.iloc[2],
                    "CLIENTE": name,
                    "PRODUTO": row.iloc[4].strip(),
                    "CAMPANHA": row.iloc[13].strip(),
                    "ENTRADA": entry,
                    "QTDE_PARCELAS": installments,
                    "VALOR_PARCELA": installment_value,
                    "VALOR_CONTRATO": entry + installments * installment_value,
                    "ENTRADA_PAGA": row.iloc[23].strip(),
                }
            )

    contracts_df = pd.DataFrame(contract_rows, columns=CONTRACT_COLUMNS)
    fetched_at = datetime.now().astimezone().isoformat(timespec="seconds")
    sheet_stats = pd.DataFrame(
        [
            {"Aba": sheet_name, "Linhas lidas": len(sheet)}
            for sheet_name, sheet in workbook.items()
        ]
    )
    return summary_df, contracts_df, fetched_at, sheet_stats


logo_column, title_column, period_column, refresh_column = st.columns(
    [1.25, 3.5, 1.8, 1.55], vertical_alignment="center"
)
with logo_column:
    st.image(str(LOGO_PATH), width=165)
with title_column:
    st.title("Painel de Resultados Comerciais")
    st.caption("Paulo Lopes Advogados • Acompanhamento comercial 2026")
with period_column:
    selected_period = st.selectbox(
        "Período",
        ["Total Geral"] + [MONTH_LABELS[month] for month in MONTH_ORDER],
    )
with refresh_column:
    refresh = st.button("Atualizar Dados", type="primary", width="stretch")
if refresh:
    st.cache_data.clear()
    st.rerun()

try:
    with st.spinner("Carregando dados atualizados do Google Sheets..."):
        summary, contracts, fetched_at, sheet_stats = load_google_data()
except Exception as error:
    st.error(
        f"Erro completo ao sincronizar com o Google Sheets "
        f"({type(error).__name__}): {error}"
    )
    st.stop()

st.sidebar.subheader("Origem e sincronização")
st.sidebar.markdown(f"[Abrir planilha do Google Sheets]({SOURCE_SHEET_URL})")
st.sidebar.metric("Abas lidas", len(sheet_stats))
st.sidebar.dataframe(sheet_stats, width="stretch", hide_index=True)
st.sidebar.caption(f"Última sincronização: {fetched_at}")

summary["MES"] = pd.Categorical(
    summary["MES"], categories=MONTH_ORDER, ordered=True
)
summary = summary.sort_values("MES")
st.caption(
    f"Fonte: Google Sheets • Última sincronização: {fetched_at} "
    "(horário local, com fuso)"
)

if selected_period == "Total Geral":
    period_summary = summary.copy()
    period_contracts = contracts.copy()
else:
    selected_month = next(
        month for month, label in MONTH_LABELS.items() if label == selected_period
    )
    period_summary = summary[summary["MES"] == selected_month].copy()
    period_contracts = contracts[contracts["MES"] == selected_month].copy()

period_leads = int(period_summary["LEADS_RECEBIDOS"].sum())
period_contract_count = int(period_summary["CONTRATOS_FECHADOS"].sum())
period_value = float(period_summary["VALOR_CONTRATOS"].sum())
period_entries = float(period_summary["ENTRADAS"].sum())
period_target = float(period_summary["META"].sum())
period_conversion = (
    period_contract_count / period_leads if period_leads else 0.0
)
period_target_progress = (
    period_entries / period_target if period_target else 0.0
)

cards = st.columns(5)
cards[0].metric("Leads recebidos", f"{period_leads:,}".replace(",", "."))
cards[1].metric("Contratos fechados", f"{period_contract_count:,}".replace(",", "."))
cards[2].metric(
    "Valor contratado",
    f"R$ {period_value:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
)
cards[3].metric(
    "Taxa de conversão",
    f"{period_conversion:.1%}",
)
cards[4].metric(
    "Meta atingida (entradas)",
    f"{period_target_progress:.1%}",
    delta=(
        f"R$ {period_entries:,.0f} / R$ {period_target:,.0f}"
        .replace(",", ".")
    ),
    delta_color="off",
)

st.divider()

left, right = st.columns(2)

with left:
    fig_contracts = px.bar(
        period_summary,
        x="MES",
        y="CONTRATOS_FECHADOS",
        text="CONTRATOS_FECHADOS",
        title="Contratos fechados por mês",
        labels={"MES": "Mês", "CONTRATOS_FECHADOS": "Contratos"},
    )
    fig_contracts.update_traces(textposition="outside")
    fig_contracts.update_traces(marker_color=BRAND_GOLD, textfont_color=BRAND_NAVY)
    fig_contracts.update_layout(showlegend=False)
    st.plotly_chart(fig_contracts, width="stretch")

with right:
    fig_value = px.bar(
        period_summary,
        x="MES",
        y=["ENTRADAS", "RECORRENCIA"],
        title="Composição dos valores",
        labels={"value": "Valor (R$)", "variable": "Tipo", "MES": "Mês"},
        barmode="group",
        color_discrete_map={"ENTRADAS": BRAND_GOLD, "RECORRENCIA": BRAND_NAVY},
    )
    st.plotly_chart(fig_value, width="stretch")

left, right = st.columns(2)

with left:
    fig_target = px.bar(
        period_summary,
        x="MES",
        y=["META", "ENTRADAS"],
        title="Meta versus entradas realizadas",
        labels={"value": "Valor (R$)", "variable": "Indicador", "MES": "Mês"},
        barmode="group",
        color_discrete_map={"META": "#D8D0BC", "ENTRADAS": BRAND_GOLD},
    )
    st.plotly_chart(fig_target, width="stretch")

with right:
    if period_contracts.empty:
        st.info("Não há linhas de contratos disponíveis.")
    else:
        products = period_contracts.groupby("PRODUTO", dropna=False).size().reset_index(name="CONTRATOS")
        products = products[products["PRODUTO"].astype(str).str.strip() != ""]
        fig_products = px.pie(
            products,
            names="PRODUTO",
            values="CONTRATOS",
            title="Contratos por produto",
            color_discrete_sequence=BRAND_PALETTE,
        )
        st.plotly_chart(fig_products, width="stretch")

st.subheader("Resumo mensal")
display_summary = period_summary[
    [
        "MES",
        "LEADS_RECEBIDOS",
        "CONTRATOS_FECHADOS",
        "CONVERSAO",
        "VALOR_CONTRATOS",
        "ENTRADAS",
        "RECORRENCIA",
        "META",
        "REALIZADO_PERCENTUAL",
        "DIFERENCA_META",
    ]
].copy()
display_summary["MES"] = display_summary["MES"].astype(str).map(MONTH_LABELS)
for column in ["LEADS_RECEBIDOS", "CONTRATOS_FECHADOS"]:
    display_summary[column] = display_summary[column].map(
        lambda value: f"{int(value):,}".replace(",", ".")
    )
display_summary["CONVERSAO"] = display_summary["CONVERSAO"].map(
    lambda value: f"{value:.1%}"
)
display_summary["REALIZADO_PERCENTUAL"] = display_summary[
    "REALIZADO_PERCENTUAL"
].map(lambda value: f"{value:.1%}")
currency_columns = [
    "VALOR_CONTRATOS",
    "ENTRADAS",
    "RECORRENCIA",
    "META",
    "DIFERENCA_META",
]
for column in currency_columns:
    display_summary[column] = display_summary[column].map(
        lambda value: f"R$ {value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    )
if selected_period == "Total Geral":
    total_row = {
        "MES": "TOTAL GERAL",
        "LEADS_RECEBIDOS": f"{period_leads:,}".replace(",", "."),
        "CONTRATOS_FECHADOS": f"{period_contract_count:,}".replace(",", "."),
        "CONVERSAO": f"{period_conversion:.1%}",
        "VALOR_CONTRATOS": f"R$ {period_value:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
        "ENTRADAS": f"R$ {period_entries:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
        "RECORRENCIA": f"R$ {period_summary['RECORRENCIA'].sum():,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
        "META": f"R$ {period_target:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
        "REALIZADO_PERCENTUAL": f"{period_target_progress:.1%}",
        "DIFERENCA_META": f"R$ {period_entries - period_target:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
    }
    display_summary = pd.concat(
        [display_summary, pd.DataFrame([total_row])], ignore_index=True
    )
st.dataframe(display_summary, width="stretch", hide_index=True)

with st.expander("Ver contratos"):
    st.dataframe(period_contracts, width="stretch", hide_index=True)
