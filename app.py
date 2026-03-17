from __future__ import annotations

import re
from pathlib import Path
from typing import Optional, Tuple

import numpy as np
import pandas as pd
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go


# ------------------------------------------------------------
# Page config
# ------------------------------------------------------------
st.set_page_config(
    page_title="Exam Finance Dashboard",
    layout="wide",
    initial_sidebar_state="expanded",
)


# ------------------------------------------------------------
# Styling
# ------------------------------------------------------------
st.markdown(
    """
    <style>
    .block-container {
        padding-top: 1.2rem;
        padding-bottom: 1.5rem;
        max-width: 96%;
    }
    .main-title {
        font-size: 2.6rem;
        font-weight: 800;
        color: #13294B;
        margin-bottom: 0.15rem;
        letter-spacing: -0.5px;
    }
    .sub-title {
        color: #4B5563;
        font-size: 1rem;
        margin-bottom: 1.0rem;
    }
    .kpi-card {
        background: linear-gradient(135deg, #ffffff 0%, #f7faff 100%);
        border: 1px solid #d9e3f0;
        border-radius: 16px;
        padding: 14px 16px 12px 16px;
        box-shadow: 0 4px 14px rgba(19, 41, 75, 0.06);
        min-height: 110px;
    }
    .kpi-label {
        color: #5B6472;
        font-size: 0.92rem;
        font-weight: 600;
        margin-bottom: 8px;
    }
    .kpi-value {
        color: #13294B;
        font-size: 2rem;
        font-weight: 800;
        line-height: 1.1;
    }
    .kpi-sub {
        color: #6B7280;
        font-size: 0.82rem;
        margin-top: 8px;
    }
    .section-card {
        background: #ffffff;
        border: 1px solid #e5ebf3;
        border-radius: 18px;
        padding: 14px 18px 10px 18px;
        box-shadow: 0 6px 18px rgba(15, 23, 42, 0.05);
        margin-bottom: 14px;
    }
    .narration-box {
        background: #f5f8fc;
        border-left: 5px solid #1f5aa6;
        border-radius: 10px;
        padding: 12px 16px;
        margin: 6px 0 10px 0;
        color: #253245;
    }
    .small-note {
        color: #667085;
        font-size: 0.85rem;
    }
    div[data-testid="stTabs"] button {
        font-weight: 600;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown('<div class="main-title">Exam Fee, Backlog, Convocation & Status Dashboard</div>', unsafe_allow_html=True)
st.markdown(
    '<div class="sub-title">Power BI style financial dashboard for batch-wise, year-wise, backlog-wise, and summer/winter analysis</div>',
    unsafe_allow_html=True,
)


# ------------------------------------------------------------
# File paths
# ------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent
DEFAULT_FEE_FILE = BASE_DIR / "Exam Fee & Convocation fee 2026-03-04 (1).xlsx"
DEFAULT_STATUS_FILE = BASE_DIR / "Exam Status 2026-03-17.xlsx"


FINANCE_COLUMNS = [
    "Exam Fee Included in Tuition",
    "Backlog Fee Paid by Student",
    "Exam Fee Paid by Student",
    "Exam Fee Included in Tuition paid by CDOE",
    "Backlog Fee Included in Tuition paid by CDOE",
    "Exam and Backlog Total",
]

STATUS_COLUMNS = [
    "Admission Cancelled",
    "Passout",
    "Passout and Convocation",
    "Pursuing",
    "Programme Continuation 1 Sem Pending",
    "Programme Continuation 2 Sem Pending",
    "Final Sem Pending",
    "Last Sem Backlog",
    "Programme Continuation 3 Sem Pending",
    "Programme Continuation 4 Sem Pending",
    "Programme Continuation 5 Sem Pending",
    "Programme Continuation 6 Sem Pending",
    "Validity Expired",
    "Grand Total",
]

CRORE = 10_000_000


# ------------------------------------------------------------
# Helpers
# ------------------------------------------------------------
def safe_read_excel(path: Path, sheet_name=0, header=None) -> pd.DataFrame:
    return pd.read_excel(path, sheet_name=sheet_name, header=header, engine="openpyxl")



def clean_text(value) -> str:
    if pd.isna(value):
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()



def normalize_batch(batch_value) -> str:
    text = clean_text(batch_value).upper()
    text = text.replace("JULY", "JUL")
    text = text.replace(" ", "-")
    text = re.sub(r"-+", "-", text)
    return text



def extract_year(batch_value: str) -> Optional[int]:
    match = re.search(r"(20\d{2})", str(batch_value))
    return int(match.group(1)) if match else None



def batch_cycle(batch_value: str) -> str:
    text = normalize_batch(batch_value)
    if "JAN" in text:
        return "JAN"
    if "JUL" in text:
        return "JUL"
    return "UNKNOWN"



def cycle_order(cycle: str) -> int:
    cycle = clean_text(cycle).upper()
    if cycle == "JAN":
        return 1
    if cycle == "JUL":
        return 2
    return 9



def exam_session_from_batch(batch_value: str) -> str:
    cycle = batch_cycle(batch_value)
    if cycle == "JAN":
        return "Winter"
    if cycle == "JUL":
        return "Summer"
    return "Unknown"



def session_order(session: str) -> int:
    session = clean_text(session).title()
    if session == "Winter":
        return 1
    if session == "Summer":
        return 2
    return 9



def program_group(programme: str) -> str:
    p = clean_text(programme).upper()
    if p.startswith("BBA"):
        return "BBA"
    if p.startswith("BCA"):
        return "BCA"
    if p.startswith("MBA"):
        return "MBA"
    if p.startswith("MCA"):
        return "MCA"
    return p if p else "Unknown"



def amount_cr(x: float) -> float:
    return float(x) / CRORE



def format_crore(x: float) -> str:
    return f"₹ {amount_cr(x):,.2f} Cr"



def format_rupees(x: float) -> str:
    return f"₹ {x:,.0f}"



def format_batch_label(batch: str) -> str:
    year = extract_year(batch)
    cycle = batch_cycle(batch)
    if year and cycle in {"JAN", "JUL"}:
        return f"{year}-{cycle}"
    return clean_text(batch)



def narrative_box(text: str):
    st.markdown(f'<div class="narration-box">{text}</div>', unsafe_allow_html=True)



def section_open(title: str):
    st.markdown(f'<div class="section-card"><h3 style="margin:0 0 8px 0; color:#13294B;">{title}</h3>', unsafe_allow_html=True)



def section_close():
    st.markdown("</div>", unsafe_allow_html=True)


@st.cache_data(show_spinner=False)
def load_exam_fee_data(path: Path) -> Tuple[pd.DataFrame, pd.DataFrame]:
    raw_fee = safe_read_excel(path, sheet_name="Exam & backlog Fee", header=None)
    raw_conv = safe_read_excel(path, sheet_name="Convocation Fee Summary", header=None)

    fee = raw_fee.iloc[4:].copy()
    fee.columns = [
        "Programme",
        "Batch",
        "Exam Fee Included in Tuition",
        "Backlog Fee Paid by Student",
        "Exam Fee Paid by Student",
        "Exam Fee Included in Tuition paid by CDOE",
        "Backlog Fee Included in Tuition paid by CDOE",
        "Exam and Backlog Total",
    ]
    fee = fee[fee["Batch"].notna()].copy()
    fee["Programme"] = fee["Programme"].ffill()
    fee = fee[fee["Batch"].astype(str).str.upper() != "TOTAL"].copy()

    for col in FINANCE_COLUMNS:
        fee[col] = pd.to_numeric(fee[col], errors="coerce").fillna(0)

    fee["Batch"] = fee["Batch"].astype(str).str.strip()
    fee["Batch Year"] = fee["Batch"].apply(extract_year)
    fee["Batch Cycle"] = fee["Batch"].apply(batch_cycle)
    fee["Batch Order"] = fee["Batch Year"].fillna(0).astype(int) * 10 + fee["Batch Cycle"].apply(cycle_order)
    fee["Exam Session"] = fee["Batch"].apply(exam_session_from_batch)
    fee["Session Order"] = fee["Exam Session"].apply(session_order)
    fee["Programme Group"] = fee["Programme"].apply(program_group)
    fee["Backlog Total"] = fee["Backlog Fee Paid by Student"] + fee["Backlog Fee Included in Tuition paid by CDOE"]
    fee["Exam Fee Total"] = (
        fee["Exam Fee Included in Tuition"]
        + fee["Exam Fee Paid by Student"]
        + fee["Exam Fee Included in Tuition paid by CDOE"]
    )
    fee["Batch Label"] = fee["Batch"].apply(format_batch_label)

    conv = raw_conv.iloc[3:].copy()
    conv.columns = ["Programme", "Batch", "National", "International", "Convocation Total"]
    conv = conv[conv["Batch"].notna()].copy()
    conv["Programme"] = conv["Programme"].ffill()
    conv = conv[conv["Programme"].astype(str).str.upper() != "GRAND TOTAL"].copy()

    for col in ["National", "International", "Convocation Total"]:
        conv[col] = pd.to_numeric(conv[col], errors="coerce").fillna(0)

    conv["Batch"] = conv["Batch"].astype(str).str.strip()
    conv["Batch Year"] = conv["Batch"].apply(extract_year)
    conv["Batch Cycle"] = conv["Batch"].apply(batch_cycle)
    conv["Batch Order"] = conv["Batch Year"].fillna(0).astype(int) * 10 + conv["Batch Cycle"].apply(cycle_order)
    conv["Exam Session"] = conv["Batch"].apply(exam_session_from_batch)
    conv["Session Order"] = conv["Exam Session"].apply(session_order)
    conv["Programme Group"] = conv["Programme"].apply(program_group)
    conv["Batch Label"] = conv["Batch"].apply(format_batch_label)

    return fee, conv


@st.cache_data(show_spinner=False)
def load_exam_status_data(path: Path) -> pd.DataFrame:
    raw = safe_read_excel(path, sheet_name="Exam Status", header=None)
    data = raw.iloc[4:].copy()
    data = data.iloc[:, :17].copy()
    data.columns = [
        "Programme",
        "Batch",
        "Marketing Agency",
        "Admission Cancelled",
        "Passout",
        "Passout and Convocation",
        "Pursuing",
        "Programme Continuation 1 Sem Pending",
        "Programme Continuation 2 Sem Pending",
        "Final Sem Pending",
        "Last Sem Backlog",
        "Programme Continuation 3 Sem Pending",
        "Programme Continuation 4 Sem Pending",
        "Programme Continuation 5 Sem Pending",
        "Programme Continuation 6 Sem Pending",
        "Validity Expired",
        "Grand Total",
    ]

    data = data[data["Batch"].notna()].copy()
    data["Programme"] = data["Programme"].ffill()
    data = data[data["Programme"].astype(str).str.upper() != "GRAND TOTAL"].copy()

    for col in STATUS_COLUMNS:
        data[col] = pd.to_numeric(data[col], errors="coerce").fillna(0)

    data["Batch"] = data["Batch"].astype(str).str.strip()
    data["Batch Year"] = data["Batch"].apply(extract_year)
    data["Batch Cycle"] = data["Batch"].apply(batch_cycle)
    data["Batch Order"] = data["Batch Year"].fillna(0).astype(int) * 10 + data["Batch Cycle"].apply(cycle_order)
    data["Exam Session"] = data["Batch"].apply(exam_session_from_batch)
    data["Session Order"] = data["Exam Session"].apply(session_order)
    data["Programme Group"] = data["Programme"].apply(program_group)
    data["Backlog Students"] = data["Last Sem Backlog"]
    data["Batch Label"] = data["Batch"].apply(format_batch_label)

    return data


@st.cache_data(show_spinner=False)
def prepare_model(fee_path: Path, status_path: Path):
    fee_df, conv_df = load_exam_fee_data(fee_path)
    status_df = load_exam_status_data(status_path)

    finance_merged = fee_df.merge(
        conv_df[["Programme", "Batch", "National", "International", "Convocation Total"]],
        on=["Programme", "Batch"],
        how="left",
    )
    finance_merged[["National", "International", "Convocation Total"]] = finance_merged[
        ["National", "International", "Convocation Total"]
    ].fillna(0)
    finance_merged["Overall Financial Total"] = finance_merged["Exam and Backlog Total"] + finance_merged["Convocation Total"]

    full = finance_merged.merge(
        status_df[
            [
                "Programme",
                "Batch",
                "Marketing Agency",
                "Admission Cancelled",
                "Passout",
                "Passout and Convocation",
                "Pursuing",
                "Programme Continuation 1 Sem Pending",
                "Programme Continuation 2 Sem Pending",
                "Final Sem Pending",
                "Last Sem Backlog",
                "Programme Continuation 3 Sem Pending",
                "Programme Continuation 4 Sem Pending",
                "Programme Continuation 5 Sem Pending",
                "Programme Continuation 6 Sem Pending",
                "Validity Expired",
                "Grand Total",
                "Backlog Students",
            ]
        ],
        on=["Programme", "Batch"],
        how="left",
    )

    status_cols_fill = [
        "Admission Cancelled",
        "Passout",
        "Passout and Convocation",
        "Pursuing",
        "Programme Continuation 1 Sem Pending",
        "Programme Continuation 2 Sem Pending",
        "Final Sem Pending",
        "Last Sem Backlog",
        "Programme Continuation 3 Sem Pending",
        "Programme Continuation 4 Sem Pending",
        "Programme Continuation 5 Sem Pending",
        "Programme Continuation 6 Sem Pending",
        "Validity Expired",
        "Grand Total",
        "Backlog Students",
    ]
    full[status_cols_fill] = full[status_cols_fill].fillna(0)
    full["Fee per Student"] = np.where(full["Grand Total"] > 0, full["Overall Financial Total"] / full["Grand Total"], 0)
    full["Backlog Fee per Backlog Student"] = np.where(
        full["Backlog Students"] > 0,
        full["Backlog Total"] / full["Backlog Students"],
        0,
    )
    return fee_df, conv_df, status_df, full


# ------------------------------------------------------------
# Sidebar inputs
# ------------------------------------------------------------
st.sidebar.header("File Selection")
fee_file_path_str = st.sidebar.text_input("Exam Fee + Convocation file path", value=str(DEFAULT_FEE_FILE))
status_file_path_str = st.sidebar.text_input("Exam Status file path", value=str(DEFAULT_STATUS_FILE))

fee_file_path = Path(fee_file_path_str)
status_file_path = Path(status_file_path_str)

if not fee_file_path.exists() or not status_file_path.exists():
    st.error("One or both Excel files were not found. Keep both Excel files in the same folder as app.py or paste the full path in the sidebar.")
    st.stop()

fee_df, conv_df, status_df, model_df = prepare_model(fee_file_path, status_file_path)

all_programmes = sorted(model_df["Programme Group"].dropna().unique().tolist())
all_years = sorted([int(y) for y in model_df["Batch Year"].dropna().unique().tolist()])
all_sessions = [s for s in ["Winter", "Summer", "Unknown"] if s in model_df["Exam Session"].unique().tolist()]
all_batches = model_df[["Batch", "Batch Order", "Batch Label"]].drop_duplicates().sort_values(["Batch Order", "Batch Label"])

st.sidebar.header("Filters")
selected_programmes = st.sidebar.multiselect("Programme", all_programmes, default=all_programmes)
selected_years = st.sidebar.multiselect("Batch Year", all_years, default=all_years)
selected_sessions = st.sidebar.multiselect("Exam Session", all_sessions, default=all_sessions)
selected_batches = st.sidebar.multiselect("Batch", all_batches["Batch"].tolist(), default=all_batches["Batch"].tolist(), format_func=lambda x: format_batch_label(x))

filtered = model_df[
    model_df["Programme Group"].isin(selected_programmes)
    & model_df["Batch Year"].isin(selected_years)
    & model_df["Exam Session"].isin(selected_sessions)
    & model_df["Batch"].isin(selected_batches)
].copy()

if filtered.empty:
    st.warning("No data available for the selected filters.")
    st.stop()

filtered = filtered.sort_values(["Batch Order", "Programme Group", "Programme"]).copy()


# ------------------------------------------------------------
# KPIs and summaries
# ------------------------------------------------------------
def kpi_card(label: str, value: str, sub: str = ""):
    st.markdown(
        f'''
        <div class="kpi-card">
            <div class="kpi-label">{label}</div>
            <div class="kpi-value">{value}</div>
            <div class="kpi-sub">{sub}</div>
        </div>
        ''',
        unsafe_allow_html=True,
    )


overall_total = filtered["Overall Financial Total"].sum()
exam_backlog_total = filtered["Exam and Backlog Total"].sum()
backlog_total = filtered["Backlog Total"].sum()
conv_total = filtered["Convocation Total"].sum()
students_total = filtered["Grand Total"].sum()
fee_per_student = overall_total / students_total if students_total else 0
backlog_students_total = filtered["Backlog Students"].sum()

c1, c2, c3, c4, c5, c6 = st.columns(6)
with c1:
    kpi_card("Overall Financial Total", format_crore(overall_total), "Exam + backlog + convocation")
with c2:
    kpi_card("Exam + Backlog Total", format_crore(exam_backlog_total), "Core examination revenue")
with c3:
    kpi_card("Backlog Total", format_crore(backlog_total), f"{(backlog_total / overall_total * 100) if overall_total else 0:.1f}% of overall total")
with c4:
    kpi_card("Convocation Total", format_crore(conv_total), f"{(conv_total / overall_total * 100) if overall_total else 0:.1f}% of overall total")
with c5:
    kpi_card("Students", f"{int(students_total):,}", f"Backlog students: {int(backlog_students_total):,}")
with c6:
    kpi_card("Fee per Student", format_rupees(fee_per_student), "Blended financial realization")

st.markdown("<div class='small-note'>All charts below are shown in ₹ Crore for cleaner presentation.</div>", unsafe_allow_html=True)
st.markdown("---")


# ------------------------------------------------------------
# Chart helpers
# ------------------------------------------------------------
PBI_COLORS = ["#1f5aa6", "#4c78a8", "#72b7b2", "#54a24b", "#e45756", "#f58518", "#b279a2"]


def base_layout(fig: go.Figure, title: str = "") -> go.Figure:
    fig.update_layout(
        title={"text": title, "x": 0.01, "xanchor": "left", "font": {"size": 20, "color": "#13294B"}},
        height=430,
        paper_bgcolor="#ffffff",
        plot_bgcolor="#ffffff",
        margin=dict(l=20, r=20, t=60, b=20),
        font=dict(color="#253245"),
        legend_title_text="",
        xaxis=dict(showgrid=False, title=None, tickangle=0),
        yaxis=dict(showgrid=True, gridcolor="#e8eef5", title="₹ Crore", zeroline=False),
    )
    fig.update_yaxes(ticksuffix=" Cr")
    return fig



def render_bar_crore(df: pd.DataFrame, x: str, y: str, title: str, color: Optional[str] = None, text_col: Optional[str] = None, horizontal: bool = False):
    plot_df = df.copy()
    plot_df[f"{y}_cr"] = plot_df[y] / CRORE
    value_col = f"{y}_cr"
    if horizontal:
        fig = px.bar(
            plot_df,
            y=x,
            x=value_col,
            color=color,
            orientation="h",
            text=text_col or value_col,
            color_discrete_sequence=PBI_COLORS,
        )
        fig.update_traces(texttemplate="%{x:.2f} Cr", textposition="outside", cliponaxis=False)
    else:
        fig = px.bar(
            plot_df,
            x=x,
            y=value_col,
            color=color,
            text=text_col or value_col,
            color_discrete_sequence=PBI_COLORS,
        )
        fig.update_traces(texttemplate="%{y:.2f} Cr", textposition="outside", cliponaxis=False)
    fig = base_layout(fig, title)
    st.plotly_chart(fig, use_container_width=True)



def render_line_crore(df: pd.DataFrame, x: str, y: str, title: str, color: Optional[str] = None):
    plot_df = df.copy()
    plot_df[f"{y}_cr"] = plot_df[y] / CRORE
    value_col = f"{y}_cr"
    fig = px.line(
        plot_df,
        x=x,
        y=value_col,
        color=color,
        markers=True,
        text=value_col,
        color_discrete_sequence=PBI_COLORS,
    )
    fig.update_traces(texttemplate="%{y:.2f} Cr", textposition="top center")
    fig = base_layout(fig, title)
    st.plotly_chart(fig, use_container_width=True)



def styled_financial_table(df: pd.DataFrame, currency_cols: list[str], integer_cols: list[str] | None = None):
    integer_cols = integer_cols or []
    format_map = {col: (lambda x: f"₹ {x/CRORE:,.2f} Cr") for col in currency_cols}
    for col in integer_cols:
        format_map[col] = lambda x: f"{x:,.0f}"
    st.dataframe(df.style.format(format_map), use_container_width=True)



def top_bottom_narration(series: pd.Series, label_top: str, label_bottom: str) -> str:
    s = series.dropna()
    if s.empty:
        return "No records available for the selected filters."
    top_idx = s.idxmax()
    bot_idx = s.idxmin()
    return (
        f"<b>{label_top}:</b> {top_idx} with <b>{format_crore(s.loc[top_idx])}</b>. &nbsp;&nbsp;"
        f"<b>{label_bottom}:</b> {bot_idx} with <b>{format_crore(s.loc[bot_idx])}</b>."
    )


# ------------------------------------------------------------
# Tabs
# ------------------------------------------------------------
tab1, tab2, tab3, tab4, tab5 = st.tabs(
    [
        "Executive Summary",
        "Batch-wise Financials",
        "Year-wise Consolidated",
        "Backlog & Session Analysis",
        "Detailed Tables",
    ]
)

with tab1:
    year_summary = (
        filtered.groupby("Batch Year", as_index=False)[["Exam Fee Total", "Backlog Total", "Convocation Total", "Overall Financial Total", "Grand Total"]]
        .sum()
        .sort_values("Batch Year")
    )
    year_summary["Fee per Student"] = np.where(year_summary["Grand Total"] > 0, year_summary["Overall Financial Total"] / year_summary["Grand Total"], 0)

    programme_summary = (
        filtered.groupby("Programme Group", as_index=False)[["Overall Financial Total", "Grand Total"]]
        .sum()
        .sort_values("Overall Financial Total", ascending=False)
    )
    programme_summary["Fee per Student"] = np.where(programme_summary["Grand Total"] > 0, programme_summary["Overall Financial Total"] / programme_summary["Grand Total"], 0)

    narrative_box(
        f"The dashboard currently reflects an <b>overall financial total of {format_crore(overall_total)}</b> across <b>{int(students_total):,}</b> students. "
        f"Backlog collections contribute <b>{format_crore(backlog_total)}</b>, while convocation contributes <b>{format_crore(conv_total)}</b>."
    )

    c1, c2 = st.columns(2)
    with c1:
        render_line_crore(year_summary, "Batch Year", "Overall Financial Total", "Year-wise Financial Trend")
    with c2:
        render_bar_crore(programme_summary, "Programme Group", "Overall Financial Total", "Programme-wise Contribution")

    narrative_box(top_bottom_narration(programme_summary.set_index("Programme Group")["Overall Financial Total"], "Highest contributing programme", "Lowest contributing programme"))

    section_open("Consolidated Financial Snapshot")
    snapshot = (
        filtered.groupby(["Programme Group", "Batch Year"], as_index=False)[["Exam Fee Total", "Backlog Total", "Convocation Total", "Overall Financial Total", "Grand Total"]]
        .sum()
        .sort_values(["Batch Year", "Programme Group"])
    )
    snapshot["Fee per Student"] = np.where(snapshot["Grand Total"] > 0, snapshot["Overall Financial Total"] / snapshot["Grand Total"], 0)
    styled_financial_table(
        snapshot,
        ["Exam Fee Total", "Backlog Total", "Convocation Total", "Overall Financial Total"],
        ["Grand Total"],
    )
    section_close()

with tab2:
    batch_view = filtered[
        [
            "Programme",
            "Programme Group",
            "Batch",
            "Batch Label",
            "Batch Year",
            "Batch Cycle",
            "Exam Session",
            "Exam Fee Total",
            "Backlog Total",
            "Convocation Total",
            "Overall Financial Total",
            "Grand Total",
            "Fee per Student",
            "Backlog Students",
            "Backlog Fee per Backlog Student",
            "Batch Order",
        ]
    ].sort_values(["Batch Order", "Programme Group", "Programme"])

    batch_chart_metric = st.selectbox(
        "Batch chart metric",
        ["Overall Financial Total", "Exam Fee Total", "Backlog Total", "Convocation Total"],
        index=0,
    )

    batch_chart = (
        batch_view.groupby(["Batch Label", "Batch Order"], as_index=False)[batch_chart_metric]
        .sum()
        .sort_values("Batch Order")
    )

    narrative_box(
        f"Batchs are arranged in proper chronological sequence for presentation. Current view highlights <b>{batch_chart_metric}</b> across all selected batches."
    )

    render_bar_crore(batch_chart, "Batch Label", batch_chart_metric, f"Batch-wise {batch_chart_metric} (Sequential Order)")

    narrative_box(top_bottom_narration(batch_chart.set_index("Batch Label")[batch_chart_metric], "Highest batch", "Lowest batch"))

    section_open("Batch-wise Financial Detail")
    display_batch = batch_view.drop(columns=["Batch Order"]).copy()
    st.dataframe(
        display_batch.style.format(
            {
                "Exam Fee Total": lambda x: f"₹ {x/CRORE:,.2f} Cr",
                "Backlog Total": lambda x: f"₹ {x/CRORE:,.2f} Cr",
                "Convocation Total": lambda x: f"₹ {x/CRORE:,.2f} Cr",
                "Overall Financial Total": lambda x: f"₹ {x/CRORE:,.2f} Cr",
                "Fee per Student": lambda x: f"₹ {x:,.0f}",
                "Backlog Fee per Backlog Student": lambda x: f"₹ {x:,.0f}",
                "Grand Total": lambda x: f"{x:,.0f}",
                "Backlog Students": lambda x: f"{x:,.0f}",
            }
        ),
        use_container_width=True,
        height=540,
    )
    section_close()

with tab3:
    year_full = (
        filtered.groupby("Batch Year", as_index=False)[["Exam Fee Total", "Backlog Total", "Convocation Total", "Overall Financial Total", "Grand Total", "Backlog Students"]]
        .sum()
        .sort_values("Batch Year")
    )
    year_full["Fee per Student"] = np.where(year_full["Grand Total"] > 0, year_full["Overall Financial Total"] / year_full["Grand Total"], 0)
    year_full["Backlog Fee per Backlog Student"] = np.where(year_full["Backlog Students"] > 0, year_full["Backlog Total"] / year_full["BacklogStudents"] if False else 0, 0)
    year_full["Backlog Fee per Backlog Student"] = np.where(year_full["Backlog Students"] > 0, year_full["Backlog Total"] / year_full["Backlog Students"], 0)

    narrative_box(
        "This section gives the consolidated year-wise financial picture across all sections, combining exam, backlog, and convocation revenue in one clean view."
    )

    c1, c2 = st.columns(2)
    with c1:
        render_bar_crore(year_full, "Batch Year", "Overall Financial Total", "Year-wise Overall Financial Total")
    with c2:
        render_bar_crore(year_full, "Batch Year", "Backlog Total", "Year-wise Backlog Collections")

    growth_text = ""
    if len(year_full) >= 2:
        first_val = year_full.iloc[0]["Overall Financial Total"]
        last_val = year_full.iloc[-1]["Overall Financial Total"]
        if first_val:
            growth = ((last_val - first_val) / first_val) * 100
            growth_text = f"Overall total moved from <b>{format_crore(first_val)}</b> in <b>{int(year_full.iloc[0]['Batch Year'])}</b> to <b>{format_crore(last_val)}</b> in <b>{int(year_full.iloc[-1]['Batch Year'])}</b>, a change of <b>{growth:.1f}%</b>."
    if growth_text:
        narrative_box(growth_text)

    section_open("Year-wise Consolidated Table")
    st.dataframe(
        year_full.style.format(
            {
                "Exam Fee Total": lambda x: f"₹ {x/CRORE:,.2f} Cr",
                "Backlog Total": lambda x: f"₹ {x/CRORE:,.2f} Cr",
                "Convocation Total": lambda x: f"₹ {x/CRORE:,.2f} Cr",
                "Overall Financial Total": lambda x: f"₹ {x/CRORE:,.2f} Cr",
                "Fee per Student": lambda x: f"₹ {x:,.0f}",
                "Backlog Fee per Backlog Student": lambda x: f"₹ {x:,.0f}",
                "Grand Total": lambda x: f"{x:,.0f}",
                "Backlog Students": lambda x: f"{x:,.0f}",
            }
        ),
        use_container_width=True,
    )
    section_close()

with tab4:
    session_summary = (
        filtered.groupby(["Exam Session", "Session Order"], as_index=False)[["Exam Fee Total", "Backlog Total", "Convocation Total", "Overall Financial Total", "Grand Total"]]
        .sum()
        .sort_values("Session Order")
    )

    backlog_summary = (
        filtered.groupby("Programme Group", as_index=False)[["Backlog Total", "Backlog Students"]]
        .sum()
        .sort_values("Backlog Total", ascending=False)
    )
    backlog_summary["Backlog Fee per Backlog Student"] = np.where(
        backlog_summary["Backlog Students"] > 0,
        backlog_summary["Backlog Total"] / backlog_summary["Backlog Students"],
        0,
    )

    narrative_box(
        "This section is presentation-ready for discussing seasonal exam patterns and backlog recovery across programmes. Values are normalized to crore for executive presentation."
    )

    c1, c2 = st.columns(2)
    with c1:
        render_bar_crore(session_summary, "Exam Session", "Overall Financial Total", "Summer vs Winter Financial Total")
    with c2:
        render_bar_crore(backlog_summary, "Programme Group", "Backlog Total", "Programme-wise Backlog Financials")

    session_narr = top_bottom_narration(session_summary.set_index("Exam Session")["Overall Financial Total"], "Stronger session", "Lower session")
    backlog_narr = top_bottom_narration(backlog_summary.set_index("Programme Group")["Backlog Total"], "Highest backlog collection", "Lowest backlog collection")
    narrative_box(session_narr + "<br><br>" + backlog_narr)

    section_open("Session-wise Consolidated Table")
    session_table = (
        filtered.groupby(["Batch Year", "Exam Session", "Session Order"], as_index=False)[["Exam Fee Total", "Backlog Total", "Convocation Total", "Overall Financial Total", "Grand Total"]]
        .sum()
        .sort_values(["Batch Year", "Session Order"])
    )
    session_table["Fee per Student"] = np.where(session_table["Grand Total"] > 0, session_table["Overall Financial Total"] / session_table["Grand Total"], 0)
    st.dataframe(
        session_table.drop(columns=["Session Order"]).style.format(
            {
                "Exam Fee Total": lambda x: f"₹ {x/CRORE:,.2f} Cr",
                "Backlog Total": lambda x: f"₹ {x/CRORE:,.2f} Cr",
                "Convocation Total": lambda x: f"₹ {x/CRORE:,.2f} Cr",
                "Overall Financial Total": lambda x: f"₹ {x/CRORE:,.2f} Cr",
                "Fee per Student": lambda x: f"₹ {x:,.0f}",
                "Grand Total": lambda x: f"{x:,.0f}",
            }
        ),
        use_container_width=True,
    )
    section_close()

with tab5:
    narrative_box("Detailed tables below can be used for review, validation, and export. The export respects the selected filters.")

    display_detailed = filtered[[
        "Programme",
        "Programme Group",
        "Batch",
        "Batch Label",
        "Batch Year",
        "Batch Cycle",
        "Exam Session",
        "Marketing Agency",
        "Exam Fee Total",
        "Backlog Total",
        "Convocation Total",
        "Overall Financial Total",
        "Grand Total",
        "Backlog Students",
        "Fee per Student",
        "Backlog Fee per Backlog Student",
        "Admission Cancelled",
        "Passout",
        "Passout and Convocation",
        "Pursuing",
        "Final Sem Pending",
        "Last Sem Backlog",
        "Validity Expired",
    ]].sort_values(["Batch Year", "Batch Cycle", "Programme Group", "Programme"])

    st.dataframe(
        display_detailed.style.format(
            {
                "Exam Fee Total": lambda x: f"₹ {x/CRORE:,.2f} Cr",
                "Backlog Total": lambda x: f"₹ {x/CRORE:,.2f} Cr",
                "Convocation Total": lambda x: f"₹ {x/CRORE:,.2f} Cr",
                "Overall Financial Total": lambda x: f"₹ {x/CRORE:,.2f} Cr",
                "Grand Total": lambda x: f"{x:,.0f}",
                "Backlog Students": lambda x: f"{x:,.0f}",
                "Fee per Student": lambda x: f"₹ {x:,.0f}",
                "Backlog Fee per Backlog Student": lambda x: f"₹ {x:,.0f}",
                "Admission Cancelled": lambda x: f"{x:,.0f}",
                "Passout": lambda x: f"{x:,.0f}",
                "Passout and Convocation": lambda x: f"{x:,.0f}",
                "Pursuing": lambda x: f"{x:,.0f}",
                "Final Sem Pending": lambda x: f"{x:,.0f}",
                "Last Sem Backlog": lambda x: f"{x:,.0f}",
                "Validity Expired": lambda x: f"{x:,.0f}",
            }
        ),
        use_container_width=True,
        height=560,
    )

    csv_data = display_detailed.to_csv(index=False).encode("utf-8")
    st.download_button(
        "Download filtered data as CSV",
        data=csv_data,
        file_name="exam_finance_dashboard_filtered_data.csv",
        mime="text/csv",
    )
