from datetime import date, datetime
from io import BytesIO
from pathlib import Path
import re
from time import time_ns
from unicodedata import normalize
from zoneinfo import ZoneInfo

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
SHEETS_XLSX_URL = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export"
FORTALEZA_TZ = ZoneInfo("America/Fortaleza")
MONTHS = {
    "JANEIRO": (1, "Janeiro"),
    "FEVEREIRO": (2, "Fevereiro"),
    "MARCO": (3, "Março"),
    "ABRIL": (4, "Abril"),
    "MAIO": (5, "Maio"),
    "JUNHO": (6, "Junho"),
    "JULHO": (7, "Julho"),
    "AGOSTO": (8, "Agosto"),
    "SETEMBRO": (9, "Setembro"),
    "OUTUBRO": (10, "Outubro"),
    "NOVEMBRO": (11, "Novembro"),
    "DEZEMBRO": (12, "Dezembro"),
}
CONTRACT_COLUMNS = [
    "MES",
    "ABA_ORIGEM",
    "LINHA_ORIGEM",
    "QTDE",
    "DATA_LEAD",
    "DATA_FECHAMENTO",
    "DATA_FECHAMENTO_ORIGINAL",
    "CLIENTE",
    "PRODUTO",
    "CAMPANHA",
    "VALOR_CONTRATO",
    "ENTRADA",
    "QTDE_PARCELAS",
    "VALOR_PARCELA",
    "ENTRADA_PAGA",
]
FORECAST_COLUMNS = [
    "MES",
    "ENTRADAS_NOVAS",
    "PARCELAS_PREVISTAS",
    "TOTAL_PREVISTO",
]

st.set_page_config(
    page_title="Paulo Lopes Advogados | Painel Comercial",
    page_icon="⚖️",
    layout="wide",
)


def normalize_header(value: object) -> str:
    text = normalize("NFKD", str(value)).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"[^A-Z0-9]+", " ", text.upper()).strip()


def parse_number(value: object) -> float:
    if isinstance(value, (int, float)):
        return float(value)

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


def format_money(value: float) -> str:
    return "R$ " + f"{value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def parse_date(value: object) -> date | None:
    if isinstance(value, (datetime, date, pd.Timestamp)):
        return pd.Timestamp(value).date()
    text = str(value).strip()
    if not text:
        return None

    for date_format in (
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d",
        "%d/%m/%Y",
        "%m/%d/%Y",
    ):
        try:
            return datetime.strptime(text, date_format).date()
        except ValueError:
            continue
    return None


def month_key(year: int, month: int) -> str:
    return f"{year:04d}-{month:02d}"


def shift_month(year: int, month: int, offset: int) -> tuple[int, int]:
    absolute_month = year * 12 + month - 1 + offset
    return absolute_month // 12, absolute_month % 12 + 1


def month_key_from_date(value: date) -> str:
    return month_key(value.year, value.month)


def month_from_name(value: object, default_year: int) -> tuple[int, int] | None:
    text = normalize_header(value)
    year_match = re.search(r"\b(20\d{2})\b", text)
    year = int(year_match.group(1)) if year_match else default_year
    for month_name, (month_number, _) in MONTHS.items():
        if re.search(rf"\b{month_name}\b", text):
            return year, month_number
    return None


def month_label(key: str, include_year: bool) -> str:
    year_text, month_text = key.split("-")
    month_number = int(month_text)
    label = next(label for number, label in MONTHS.values() if number == month_number)
    return f"{label} {year_text}" if include_year else label


def find_header(
    sheet: pd.DataFrame, required_headers: set[str]
) -> tuple[int, dict[str, int]] | None:
    for row_index, row in sheet.iterrows():
        columns: dict[str, int] = {}
        for column_index, value in enumerate(row.tolist()):
            header = normalize_header(value)
            if header:
                columns.setdefault(header, column_index)
        if required_headers.issubset(columns):
            return int(row_index), columns
    return None


def find_result_header(
    sheet: pd.DataFrame, required_headers: set[str]
) -> tuple[int, dict[str, list[int]]] | None:
    for row_index, row in sheet.iterrows():
        columns: dict[str, list[int]] = {}
        for column_index, value in enumerate(row.tolist()):
            header = normalize_header(value)
            if header:
                columns.setdefault(header, []).append(column_index)
        if required_headers.issubset(columns):
            return int(row_index), columns
    return None


def value_at(row: pd.Series, columns: dict[str, int], header: str) -> object:
    column_index = columns.get(header)
    if column_index is None or column_index >= len(row):
        return ""
    return row.iloc[column_index]


def read_google_workbook() -> dict[str, pd.DataFrame]:
    response = requests.get(
        SHEETS_XLSX_URL,
        params={"format": "xlsx", "cache_bust": time_ns()},
        timeout=60,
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
            dtype=object,
            keep_default_na=False,
            engine="openpyxl",
        )
    except Exception as error:
        raise ValueError(
            f"Falha ao interpretar o XLSX exportado pelo Google Sheets: "
            f"{type(error).__name__}: {error}"
        ) from error


def parse_result_summary(
    sheet: pd.DataFrame, default_year: int
) -> tuple[dict[str, dict[str, float | str]], list[str]]:
    summary_header = find_result_header(
        sheet,
        {"MES", "LEADS RECEBIDOS", "CONTRATOS FECHADOS", "VALOR DOS CONTRATOS"},
    )
    target_header = find_result_header(sheet, {"MES", "META"})
    if summary_header is None or target_header is None:
        raise ValueError(
            "Não foi possível localizar os cabeçalhos mensais e de meta "
            "na aba RESULTADO."
        )

    summary_index, summary_columns = summary_header
    target_index, target_columns = target_header
    month_columns = summary_columns["MES"]
    summary_month_column = month_columns[0]
    target_month_column = target_columns["MES"][-1]
    summary_single_columns = {
        header: positions[0] for header, positions in summary_columns.items()
    }
    summary_single_columns["MES"] = summary_month_column
    target_single_columns = {
        header: positions[-1] for header, positions in target_columns.items()
    }
    target_single_columns["MES"] = target_month_column
    summary: dict[str, dict[str, float | str]] = {}
    source_months = []

    for _, row in sheet.iloc[summary_index + 1 :].iterrows():
        month_data = month_from_name(row.iloc[summary_month_column], default_year)
        if month_data is None:
            if summary:
                break
            continue
        year, month = month_data
        key = month_key(year, month)
        summary[key] = {
            "MES": key,
            "LEADS_RECEBIDOS": parse_number(
                value_at(row, summary_single_columns, "LEADS RECEBIDOS")
            ),
            "RESUMO_CONTRATOS": parse_number(
                value_at(row, summary_single_columns, "CONTRATOS FECHADOS")
            ),
            "RESUMO_VALOR_CONTRATOS": parse_number(
                value_at(row, summary_single_columns, "VALOR DOS CONTRATOS")
            ),
        }
        source_months.append(key)

    for _, row in sheet.iloc[target_index + 1 :].iterrows():
        month_data = month_from_name(row.iloc[target_month_column], default_year)
        if month_data is None:
            if any("META" in item for item in summary.values()):
                break
            continue
        year, month = month_data
        key = month_key(year, month)
        summary.setdefault(key, {"MES": key, "LEADS_RECEBIDOS": 0.0})
        summary[key]["META"] = parse_number(
            value_at(row, target_single_columns, "META")
        )

    for key in summary:
        summary[key].setdefault("META", 0.0)
    return summary, source_months


def extract_contracts(
    workbook: dict[str, pd.DataFrame], default_year: int
) -> tuple[pd.DataFrame, list[str], list[dict[str, str]]]:
    required_headers = {
        "NOME LEAD",
        "VALOR DO NEGOCIO",
        "ENTRADA",
        "QTDE PARCELAS",
        "VALOR PARCELA",
    }
    close_date_headers = {"DATA FECHAMENTO", "CONTRATO FECHADO"}
    records: list[dict[str, object]] = []
    contract_sheets: list[str] = []
    warnings: list[dict[str, str]] = []

    for sheet_name, sheet in workbook.items():
        if normalize_header(sheet_name) == "RESULTADO":
            continue
        header_result = find_header(sheet, required_headers)
        if header_result is None:
            continue

        header_index, columns = header_result
        close_date_column = next(
            (columns[name] for name in close_date_headers if name in columns),
            None,
        )
        if close_date_column is None:
            warnings.append(
                {
                    "Aba": sheet_name,
                    "Detalhe": "Cabeçalho de data de fechamento ausente; "
                    "parcelas desta aba não podem ser projetadas.",
                }
            )
            continue

        contract_sheets.append(sheet_name)
        sheet_month = month_from_name(sheet_name, default_year)

        for row_index, row in sheet.iloc[header_index + 1 :].iterrows():
            name = str(value_at(row, columns, "NOME LEAD")).strip()
            raw_close_date = row.iloc[close_date_column]
            close_date = parse_date(raw_close_date)
            entry = parse_number(value_at(row, columns, "ENTRADA"))
            installment_count = parse_number(
                value_at(row, columns, "QTDE PARCELAS")
            )
            installment_value = parse_number(
                value_at(row, columns, "VALOR PARCELA")
            )
            contract_value = parse_number(
                value_at(row, columns, "VALOR DO NEGOCIO")
            )

            if not name:
                if entry or installment_count or installment_value or contract_value:
                    warnings.append(
                        {
                            "Aba": sheet_name,
                            "Detalhe": f"Linha {row_index + 1}: há valores financeiros, "
                            "mas o nome do cliente está vazio.",
                        }
                    )
                continue

            if close_date:
                period = month_key_from_date(close_date)
            elif sheet_month:
                period = month_key(*sheet_month)
            else:
                period = ""

            record = {
                "MES": period,
                "ABA_ORIGEM": sheet_name,
                "LINHA_ORIGEM": int(row_index + 1),
                "QTDE": value_at(row, columns, "QTDE"),
                "DATA_LEAD": value_at(row, columns, "DATA LEAD"),
                "DATA_FECHAMENTO": pd.Timestamp(close_date) if close_date else pd.NaT,
                "DATA_FECHAMENTO_ORIGINAL": str(raw_close_date).strip(),
                "CLIENTE": name,
                "PRODUTO": str(value_at(row, columns, "PRODUTO")).strip(),
                "CAMPANHA": str(value_at(row, columns, "CAMPANHA")).strip(),
                "VALOR_CONTRATO": contract_value,
                "ENTRADA": entry,
                "QTDE_PARCELAS": installment_count,
                "VALOR_PARCELA": installment_value,
                "ENTRADA_PAGA": str(value_at(row, columns, "ENTRADA PAGA")).strip(),
            }
            records.append(record)

            if installment_count > 0 and installment_value > 0 and close_date is None:
                warnings.append(
                    {
                        "Aba": sheet_name,
                        "Detalhe": f"Linha {row_index + 1} ({name}): data de fechamento "
                        f"inválida {record['DATA_FECHAMENTO_ORIGINAL']!r}; "
                        "parcelas não projetadas.",
                    }
                )
            if installment_count > 0 and not installment_count.is_integer():
                warnings.append(
                    {
                        "Aba": sheet_name,
                        "Detalhe": f"Linha {row_index + 1} ({name}): quantidade de "
                        f"parcelas não inteira ({installment_count}); "
                        "parcelas não projetadas.",
                    }
                )

    if not contract_sheets:
        raise ValueError(
            "O XLSX foi baixado, mas não encontrei abas mensais com os cabeçalhos "
            "de contratos e pagamento esperados."
        )
    contracts = pd.DataFrame(records, columns=CONTRACT_COLUMNS)
    return contracts, contract_sheets, warnings


def build_forecast(
    contracts: pd.DataFrame, today: date
) -> tuple[pd.DataFrame, pd.DataFrame, str]:
    installment_rows = []
    invalid_installment_date = None

    for _, contract in contracts.iterrows():
        count = float(contract["QTDE_PARCELAS"])
        amount = float(contract["VALOR_PARCELA"])
        if count <= 0 or amount <= 0:
            continue
        if not count.is_integer():
            continue
        if pd.isna(contract["DATA_FECHAMENTO"]):
            invalid_installment_date = invalid_installment_date or str(
                contract["DATA_FECHAMENTO_ORIGINAL"]
            )
            continue

        close_date = contract["DATA_FECHAMENTO"].date()
        for installment_number in range(1, int(count) + 1):
            year, month = shift_month(
                close_date.year, close_date.month, installment_number
            )
            installment_rows.append(
                {
                    "MES": month_key(year, month),
                    "MES_FECHAMENTO": month_key_from_date(close_date),
                    "CLIENTE": contract["CLIENTE"],
                    "ABA_ORIGEM": contract["ABA_ORIGEM"],
                    "LINHA_ORIGEM": contract["LINHA_ORIGEM"],
                    "NUMERO_PARCELA": installment_number,
                    "TOTAL_PARCELAS": int(count),
                    "VALOR": amount,
                }
            )

    installments = pd.DataFrame(
        installment_rows,
        columns=[
            "MES",
            "MES_FECHAMENTO",
            "CLIENTE",
            "ABA_ORIGEM",
            "LINHA_ORIGEM",
            "NUMERO_PARCELA",
            "TOTAL_PARCELAS",
            "VALOR",
        ],
    )
    next_year, next_month = shift_month(today.year, today.month, 1)
    first_future_month = month_key(next_year, next_month)

    if installments.empty:
        return (
            pd.DataFrame(columns=FORECAST_COLUMNS),
            installments,
            first_future_month,
        )

    entries = contracts[contracts["DATA_FECHAMENTO"].notna()].copy()
    entries["MES"] = entries["DATA_FECHAMENTO"].map(
        lambda value: month_key_from_date(value.date())
    )
    entries = entries.groupby("MES")["ENTRADA"].sum()
    installment_totals = installments.groupby("MES")["VALOR"].sum()

    last_installment_month = str(installments["MES"].max())
    cursor_year, cursor_month = int(first_future_month[:4]), int(
        first_future_month[5:7]
    )
    last_year, last_month = int(last_installment_month[:4]), int(
        last_installment_month[5:7]
    )
    forecast_rows = []
    while (cursor_year, cursor_month) <= (last_year, last_month):
        key = month_key(cursor_year, cursor_month)
        new_entries = round(float(entries.get(key, 0.0)), 2)
        recurring = round(float(installment_totals.get(key, 0.0)), 2)
        forecast_rows.append(
            {
                "MES": key,
                "ENTRADAS_NOVAS": new_entries,
                "PARCELAS_PREVISTAS": recurring,
                "TOTAL_PREVISTO": round(new_entries + recurring, 2),
            }
        )
        cursor_year, cursor_month = shift_month(cursor_year, cursor_month, 1)

    return pd.DataFrame(forecast_rows, columns=FORECAST_COLUMNS), installments, first_future_month


def load_google_data():
    response_workbook = read_google_workbook()
    if "RESULTADO" not in response_workbook:
        raise ValueError(
            "A aba RESULTADO não está presente no XLSX do Google Sheets. "
            f"Abas recebidas: {', '.join(response_workbook)}."
        )

    current_time = datetime.now(FORTALEZA_TZ)
    result_sheet = response_workbook["RESULTADO"]
    title_cells = " ".join(
        str(value)
        for row in result_sheet.head(3).itertuples(index=False, name=None)
        for value in row
    )
    year_match = re.search(r"\b(20\d{2})\b", title_cells)
    default_year = (
        int(year_match.group(1)) if year_match else current_time.year
    )
    summary_source, source_months = parse_result_summary(
        result_sheet, default_year
    )
    contracts, contract_sheets, warnings = extract_contracts(
        response_workbook, default_year
    )

    valid_contracts = contracts[contracts["MES"] != ""]
    detail_months = set(valid_contracts["MES"])
    sheet_months = {
        month_key(*month_data)
        for sheet_name in response_workbook
        if (month_data := month_from_name(sheet_name, default_year)) is not None
    }
    all_months = sorted(set(summary_source) | detail_months | sheet_months)
    summary_rows = []
    for month in all_months:
        monthly = valid_contracts[valid_contracts["MES"] == month]
        source = summary_source.get(month, {})
        leads = float(source.get("LEADS_RECEBIDOS", 0.0))
        target = float(source.get("META", 0.0))
        contract_count = len(monthly)
        contract_value = float(monthly["VALOR_CONTRATO"].sum())
        entries = float(monthly["ENTRADA"].sum())
        conversion = contract_count / leads if leads else 0.0
        target_progress = entries / target if target else 0.0
        summary_rows.append(
            {
                "MES": month,
                "LEADS_RECEBIDOS": leads,
                "CONTRATOS_FECHADOS": contract_count,
                "CONVERSAO": conversion,
                "VALOR_CONTRATOS": contract_value,
                "ENTRADAS": entries,
                "META": target,
                "REALIZADO_PERCENTUAL": target_progress,
                "DIFERENCA_META": entries - target,
            }
        )
    summary_df = pd.DataFrame(summary_rows)

    forecast, installments, first_future_month = build_forecast(
        contracts, current_time.date()
    )
    installment_totals = (
        installments.groupby("MES")["VALOR"].sum()
        if not installments.empty
        else pd.Series(dtype=float)
    )
    generated_mask = (
        contracts["MES"].ne("")
        & contracts["QTDE_PARCELAS"].gt(0)
        & contracts["QTDE_PARCELAS"].map(float.is_integer)
        & contracts["VALOR_PARCELA"].gt(0)
    )
    generated_totals = (
        contracts.loc[generated_mask]
        .groupby("MES")["VALOR_PARCELA"]
        .sum()
    )
    summary_df["RECORRENCIA_PREVISTA"] = (
        summary_df["MES"].map(installment_totals).fillna(0.0)
    )
    summary_df["RECORRENCIA_GERADA"] = (
        summary_df["MES"].map(generated_totals).fillna(0.0)
    )
    result_count = sum(
        float(item.get("RESUMO_CONTRATOS", 0.0))
        for item in summary_source.values()
    )
    result_value = sum(
        float(item.get("RESUMO_VALOR_CONTRATOS", 0.0))
        for item in summary_source.values()
    )
    detail_count = len(contracts)
    detail_value = float(contracts["VALOR_CONTRATO"].sum())
    if result_count != detail_count or abs(result_value - detail_value) > 0.01:
        warnings.append(
            {
                "Aba": "RESULTADO",
                "Detalhe": (
                    f"O resumo informa {result_count:.0f} contratos e "
                    f"{format_money(result_value)}; as abas de detalhe contêm "
                    f"{detail_count} contratos e {format_money(detail_value)}."
                ),
            }
        )

    sheet_stats = pd.DataFrame(
        [
            {
                "Aba": sheet_name,
                "Linhas lidas": len(sheet),
                "Tipo": (
                    "Detalhe de contratos"
                    if sheet_name in contract_sheets
                    else "Resumo" if sheet_name == "RESULTADO" else "Outra"
                ),
            }
            for sheet_name, sheet in response_workbook.items()
        ]
    )
    fetched_at = current_time.strftime("%d/%m/%Y %H:%M:%S")
    metadata = {
        "warnings": warnings,
        "contract_count": detail_count,
        "contract_value": detail_value,
        "summary_contract_count": result_count,
        "summary_contract_value": result_value,
        "source_months": source_months,
        "all_months": all_months,
        "first_future_month": first_future_month,
        "forecast_installments": installments,
        "generated_recurrence_total": float(
            contracts.loc[generated_mask, "VALOR_PARCELA"].sum()
        ),
    }
    return summary_df, contracts, forecast, fetched_at, sheet_stats, metadata


logo_column, title_column, period_column, refresh_column = st.columns(
    [1.25, 3.5, 1.8, 1.55], vertical_alignment="center"
)
with logo_column:
    st.image(str(LOGO_PATH), width=165)
with title_column:
    st.title("Painel de Resultados Comerciais")
    st.caption("Paulo Lopes Advogados • Acompanhamento comercial 2026")
period_placeholder = period_column.empty()
with refresh_column:
    refresh = st.button("Atualizar Dados", type="primary", width="stretch")
if refresh:
    st.cache_data.clear()
    st.rerun()

try:
    with st.spinner("Baixando todas as abas do Google Sheets..."):
        (
            summary,
            contracts,
            cash_forecast,
            fetched_at,
            sheet_stats,
            metadata,
        ) = load_google_data()
except Exception as error:
    st.error(
        f"Erro completo ao sincronizar com o Google Sheets "
        f"({type(error).__name__}): {error}"
    )
    st.stop()

all_months = metadata["all_months"]
include_year = len({key[:4] for key in all_months}) > 1
month_labels = {key: month_label(key, include_year) for key in all_months}
period_options = ["Total Geral"] + [month_labels[key] for key in all_months]
if st.session_state.get("period_filter") not in period_options:
    st.session_state["period_filter"] = "Total Geral"
with period_placeholder:
    selected_period = st.selectbox(
        "Período", period_options, key="period_filter"
    )

st.sidebar.subheader("Origem e sincronização")
st.sidebar.markdown(f"[Abrir planilha do Google Sheets]({SOURCE_SHEET_URL})")
st.sidebar.metric("Abas lidas", len(sheet_stats))
st.sidebar.dataframe(sheet_stats, width="stretch", hide_index=True)
st.sidebar.caption(f"Última sincronização: {fetched_at} (America/Fortaleza)")
st.caption(
    f"Fonte: Google Sheets • Última sincronização: {fetched_at} "
    "(America/Fortaleza)"
)

if metadata["warnings"]:
    with st.sidebar.expander(
        f"Avisos de qualidade dos dados ({len(metadata['warnings'])})",
        expanded=True,
    ):
        for warning in metadata["warnings"]:
            st.warning(f"{warning['Aba']}: {warning['Detalhe']}")

summary["MES"] = pd.Categorical(
    summary["MES"], categories=all_months, ordered=True
)
summary = summary.sort_values("MES")
contracts["MES"] = pd.Categorical(
    contracts["MES"], categories=all_months, ordered=True
)
if selected_period == "Total Geral":
    period_summary = summary.copy()
    period_contracts = contracts.copy()
    forecast_view = cash_forecast.copy()
    selected_due_installments = pd.DataFrame(
        columns=metadata["forecast_installments"].columns
    )
else:
    selected_month = next(
        key for key, label in month_labels.items() if label == selected_period
    )
    period_summary = summary[summary["MES"] == selected_month].copy()
    period_contracts = contracts[contracts["MES"] == selected_month].copy()
    selected_due_installments = metadata["forecast_installments"].loc[
        metadata["forecast_installments"]["MES"] == selected_month
    ].copy()
    forecast_view = pd.DataFrame(
        [
            {
                "MES": selected_month,
                "ENTRADAS_NOVAS": float(
                    period_contracts.loc[
                        period_contracts["DATA_FECHAMENTO"].notna(), "ENTRADA"
                    ].sum()
                ),
                "PARCELAS_PREVISTAS": round(
                    float(selected_due_installments["VALOR"].sum()), 2
                ),
            }
        ]
    )
    forecast_view["TOTAL_PREVISTO"] = (
        forecast_view["ENTRADAS_NOVAS"] + forecast_view["PARCELAS_PREVISTAS"]
    )

period_leads = int(period_summary["LEADS_RECEBIDOS"].sum())
period_contract_count = len(period_contracts)
period_value = float(period_contracts["VALOR_CONTRATO"].sum())
period_entries = float(period_contracts["ENTRADA"].sum())
period_target = float(period_summary["META"].sum())
period_conversion = period_contract_count / period_leads if period_leads else 0.0
period_target_progress = period_entries / period_target if period_target else 0.0

if selected_period == "Total Geral":
    recurrence_expected = round(
        float(metadata["forecast_installments"]["VALOR"].sum()), 2
    )
    recurrence_generated = round(
        float(metadata["generated_recurrence_total"]), 2
    )
else:
    recurrence_expected = round(
        float(selected_due_installments["VALOR"].sum()), 2
    )
    generated_mask = (
        period_contracts["QTDE_PARCELAS"].gt(0)
        & period_contracts["QTDE_PARCELAS"].map(float.is_integer)
        & period_contracts["VALOR_PARCELA"].gt(0)
    )
    recurrence_generated = round(
        float(period_contracts.loc[generated_mask, "VALOR_PARCELA"].sum()), 2
    )

cards = st.columns(7)
cards[0].metric("Leads recebidos", f"{period_leads:,}".replace(",", "."))
cards[1].metric("Contratos fechados", f"{period_contract_count:,}".replace(",", "."))
cards[2].metric(
    "Valor contratado",
    f"R$ {period_value:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
)
cards[3].metric("Taxa de conversão", f"{period_conversion:.1%}")
cards[4].metric(
    "Meta atingida (entradas)",
    f"{period_target_progress:.1%}",
    delta=f"R$ {period_entries:,.0f} / R$ {period_target:,.0f}".replace(",", "."),
    delta_color="off",
)
cards[5].metric(
    "Recorrência prevista",
    format_money(recurrence_expected),
    help=(
        "No mês selecionado, parcelas com vencimento naquele mês. "
        "No total geral, todas as parcelas geradas na planilha."
    ),
)
cards[6].metric(
    "Recorrência gerada",
    format_money(recurrence_generated),
    help=(
        "Soma do valor mensal de parcelas criado pelos contratos fechados "
        "no período selecionado."
    ),
)

if selected_period != "Total Geral":
    st.subheader("Parcelas que vencem no mês selecionado")
    if selected_due_installments.empty:
        st.info("Não há parcelas previstas para vencer neste mês.")
    else:
        due_display = selected_due_installments[
            [
                "CLIENTE",
                "MES_FECHAMENTO",
                "NUMERO_PARCELA",
                "TOTAL_PARCELAS",
                "VALOR",
            ]
        ].copy()
        due_display["MES_FECHAMENTO"] = due_display["MES_FECHAMENTO"].map(
            lambda key: month_label(key, include_year)
        )
        due_display["PARCELA"] = due_display.apply(
            lambda row: (
                f"{int(row['NUMERO_PARCELA'])}/{int(row['TOTAL_PARCELAS'])}"
            ),
            axis=1,
        )
        due_display["VALOR"] = due_display["VALOR"].map(format_money)
        due_display = due_display[
            ["CLIENTE", "MES_FECHAMENTO", "PARCELA", "VALOR"]
        ].rename(
            columns={
                "CLIENTE": "Nome do Cliente",
                "MES_FECHAMENTO": "Mês de Fechamento",
                "PARCELA": "Número da Parcela",
                "VALOR": "Valor da Parcela",
            }
        )
        st.dataframe(due_display, width="stretch", hide_index=True)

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
    fig_contracts.update_traces(
        textposition="outside", marker_color=BRAND_GOLD, textfont_color=BRAND_NAVY
    )
    fig_contracts.update_layout(showlegend=False)
    st.plotly_chart(fig_contracts, width="stretch")

with right:
    fig_value = px.bar(
        period_summary,
        x="MES",
        y=["ENTRADAS", "RECORRENCIA_PREVISTA", "RECORRENCIA_GERADA"],
        title="Entradas e recorrência prevista/gerada",
        labels={"value": "Valor (R$)", "variable": "Tipo", "MES": "Mês"},
        barmode="group",
        color_discrete_map={
            "ENTRADAS": BRAND_GOLD,
            "RECORRENCIA_PREVISTA": BRAND_NAVY,
            "RECORRENCIA_GERADA": "#C6B783",
        },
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
        products = (
            period_contracts.groupby("PRODUTO", dropna=False)
            .size()
            .reset_index(name="CONTRATOS")
        )
        products = products[products["PRODUTO"].astype(str).str.strip() != ""]
        if products.empty:
            st.info("Não há categorias de produto preenchidas para este período.")
        else:
            fig_products = px.pie(
                products,
                names="PRODUTO",
                values="CONTRATOS",
                title="Contratos por produto",
                color_discrete_sequence=BRAND_PALETTE,
            )
            st.plotly_chart(fig_products, width="stretch")

st.subheader("Previsão de Caixa por Mês (Entradas + Parcelas Previstas)")
if selected_period == "Total Geral":
    st.caption(
        "Projeção das parcelas já contratadas a partir do próximo mês. "
        "Entradas novas aparecem apenas quando há contrato registrado com "
        "fechamento futuro; não são estimadas vendas ainda não contratadas."
    )
else:
    st.caption(
        "Visão do período selecionado: entradas dos contratos fechados no mês "
        "e parcelas previstas para vencer no mesmo mês."
    )

if forecast_view.empty:
    st.info("Não há parcelas futuras com data válida para projetar.")
else:
    forecast_view = forecast_view.copy()
    forecast_include_year = len(set(forecast_view["MES"].str[:4])) > 1
    forecast_view["MES_LABEL"] = forecast_view["MES"].map(
        lambda key: month_label(key, forecast_include_year)
    )
    fig_cash = px.bar(
        forecast_view,
        x="MES_LABEL",
        y=["ENTRADAS_NOVAS", "PARCELAS_PREVISTAS"],
        title="Fluxo de caixa previsto",
        labels={
            "MES_LABEL": "Mês",
            "value": "Valor (R$)",
            "variable": "Componente",
        },
        barmode="stack",
        color_discrete_map={
            "ENTRADAS_NOVAS": BRAND_GOLD,
            "PARCELAS_PREVISTAS": BRAND_NAVY,
        },
    )
    fig_cash.update_layout(legend_title_text="")
    st.plotly_chart(fig_cash, width="stretch")

    cash_table = forecast_view[
        ["MES_LABEL", "ENTRADAS_NOVAS", "PARCELAS_PREVISTAS", "TOTAL_PREVISTO"]
    ].rename(
        columns={
            "MES_LABEL": "MÊS",
            "ENTRADAS_NOVAS": "ENTRADAS NOVAS",
            "PARCELAS_PREVISTAS": "PARCELAS PREVISTAS",
            "TOTAL_PREVISTO": "TOTAL PREVISTO",
        }
    )
    for column in ["ENTRADAS NOVAS", "PARCELAS PREVISTAS", "TOTAL PREVISTO"]:
        cash_table[column] = cash_table[column].map(
            lambda value: f"R$ {value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        )
    st.dataframe(cash_table, width="stretch", hide_index=True)

st.subheader("Resumo mensal")
display_summary = period_summary[
    [
        "MES",
        "LEADS_RECEBIDOS",
        "CONTRATOS_FECHADOS",
        "CONVERSAO",
        "VALOR_CONTRATOS",
        "ENTRADAS",
        "RECORRENCIA_PREVISTA",
        "RECORRENCIA_GERADA",
        "META",
        "REALIZADO_PERCENTUAL",
        "DIFERENCA_META",
    ]
].copy()
display_summary["MES"] = display_summary["MES"].astype(str).map(month_labels)
for column in ["LEADS_RECEBIDOS", "CONTRATOS_FECHADOS"]:
    display_summary[column] = display_summary[column].map(
        lambda value: f"{int(value):,}".replace(",", ".")
    )
for column in ["CONVERSAO", "REALIZADO_PERCENTUAL"]:
    display_summary[column] = display_summary[column].map(
        lambda value: f"{value:.1%}"
    )
for column in [
    "VALOR_CONTRATOS",
    "ENTRADAS",
    "RECORRENCIA_PREVISTA",
    "RECORRENCIA_GERADA",
    "META",
    "DIFERENCA_META",
]:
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
        "RECORRENCIA_PREVISTA": format_money(recurrence_expected),
        "RECORRENCIA_GERADA": format_money(recurrence_generated),
        "META": f"R$ {period_target:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
        "REALIZADO_PERCENTUAL": f"{period_target_progress:.1%}",
        "DIFERENCA_META": f"R$ {period_entries - period_target:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
    }
    display_summary = pd.concat(
        [display_summary, pd.DataFrame([total_row])], ignore_index=True
    )
st.dataframe(display_summary, width="stretch", hide_index=True)

with st.expander("Ver contratos e dados de pagamento"):
    contract_display = period_contracts.copy()
    contract_display["MES"] = contract_display["MES"].astype(str).map(
        lambda key: month_labels.get(key, key)
    )
    contract_display = contract_display.astype(str)
    st.dataframe(contract_display, width="stretch", hide_index=True)

with st.expander("Ver parcelas projetadas"):
    installment_display = metadata["forecast_installments"].copy()
    if selected_period != "Total Geral":
        installment_display = installment_display[
            installment_display["MES"] == selected_month
        ]
    if installment_display.empty:
        st.info("Nenhuma parcela projetada para este período.")
    else:
        installment_include_year = len(
            set(installment_display["MES"].str[:4])
        ) > 1
        installment_display["MES"] = installment_display["MES"].map(
            lambda key: month_label(key, installment_include_year)
        )
        st.dataframe(installment_display, width="stretch", hide_index=True)
