import base64
import glob
import io
import os
import traceback
from datetime import date
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from PIL import Image

from Helper import (
    NelsonSiegelSvenssonCurve,
    calculate,
    date_ibpa,
    download_repo_zip,
    nss,
)

# ==========================================
# CONSTANTS
# ==========================================
POLICY_TEMPLATE = "Templates/Input dd-mm-yyyy.xlsx"
LIFE_TABLE_TEMPLATE = "Templates/Mortality Table.xlsx"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
REQUIRED_SHEETS = ["Term Life", "Whole Life", "Endowment", "Groups"]
PRODUCT_SHEETS = ["Term Life", "Whole Life", "Endowment"]

PAGES = [
    "Home",
    "Adjustment",
    "1. Data & Assumptions",
    "2. Yield Curve",
    "3. Run Valuation",
    "4. Results & Export",
    "5. Dashboard",
]

BUCKET_LABELS = {
    "A": "A: Onerous",
    "B": "B: No significant risk of becoming onerous",
    "C": "C: Remaining contracts",
}

# ---- PRISM brand palette (taken from the logo) ----
PRISM_BLUE = "#0098db"
PRISM_GREEN = "#00a85a"
PRISM_ORANGE = "#f58634"
PRISM_INK = "#3a3a3c"          # charcoal used in the PRISM wordmark
PRISM_GRADIENT = f"linear-gradient(90deg, {PRISM_BLUE} 0%, {PRISM_GREEN} 50%, {PRISM_ORANGE} 100%)"
PRISM_NAME = "PRISM"
PRISM_TAGLINE = "Predictive Risk Simulation and Modelling"

BUCKET_COLORS = {
    "A: Onerous": PRISM_ORANGE,
    "B: No significant risk of becoming onerous": PRISM_GREEN,
    "C: Remaining contracts": PRISM_BLUE,
}

ASSET_DIR = Path(__file__).parent / "assets"

# Used only if assets/prism_mark.png is missing: a minimal three-blade stand-in for the logo.
_FALLBACK_MARK_SVG = (
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">'
    f'<path d="M48 6 C62 8 60 30 44 52 C40 36 40 20 48 6Z" fill="{PRISM_ORANGE}"/>'
    f'<path d="M52 40 C74 36 90 60 96 90 C80 84 62 70 52 40Z" fill="{PRISM_GREEN}"/>'
    f'<path d="M6 88 C20 76 42 84 66 66 C64 90 36 96 6 88Z" fill="{PRISM_BLUE}"/></svg>'
)


@st.cache_resource(show_spinner=False)
def mark_data_uri() -> str:
    """PRISM logo mark as an inline data URI (works in HTML without static file serving)."""
    path = ASSET_DIR / "prism_mark.png"
    try:
        return "data:image/png;base64," + base64.b64encode(path.read_bytes()).decode()
    except OSError:
        return "data:image/svg+xml;base64," + base64.b64encode(_FALLBACK_MARK_SVG.encode()).decode()


def page_icon():
    try:
        return Image.open(ASSET_DIR / "prism_mark.png")
    except OSError:
        return "📊"


def prism_layout(fig, height: int, **kw):
    """Shared Plotly styling so every chart carries the PRISM look."""
    fig.update_layout(
        template="plotly_white", height=height,
        font=dict(family="Inter, Segoe UI, system-ui, sans-serif"),
        colorway=[PRISM_BLUE, PRISM_GREEN, PRISM_ORANGE],
        **kw,
    )
    return fig

# ==========================================
# PAGE CONFIG & STYLING
# ==========================================
st.set_page_config(
    page_title="PSAK 117 / IFRS 17 Valuation Engine",
    page_icon=page_icon(),
    layout="wide",
    initial_sidebar_state="expanded",
)

# Theme-neutral styling: translucent surfaces work in both light and dark mode.
# Brand colours come from the PRISM logo: blue #0098db, green #00a85a, orange #f58634.
st.markdown(
    f"""
    <style>
    :root {{
        --prism-blue: {PRISM_BLUE};
        --prism-green: {PRISM_GREEN};
        --prism-orange: {PRISM_ORANGE};
        --prism-ink: {PRISM_INK};
        --prism-gradient: {PRISM_GRADIENT};
        --prism-surface: rgba(128,128,128,0.07);
        --prism-border: rgba(128,128,128,0.22);
    }}
    .block-container {{ padding-top: 4rem; max-width: 1400px; }}

    /* ---- Page header ---- */
    .prism-header {{ display: flex; align-items: center; gap: 16px; margin-bottom: 6px; }}
    .prism-header img {{ width: 46px; height: auto; flex: none; }}
    .prism-title {{ font-size: 2.1rem; font-weight: 700; letter-spacing: -0.5px; line-height: 1.15; }}
    .prism-caption {{ opacity: 0.7; font-size: 0.95rem; margin-top: 2px; }}
    .prism-rule {{
        height: 4px; border-radius: 999px; background: var(--prism-gradient);
        margin: 10px 0 22px 0; max-width: 220px;
    }}

    /* ---- Home hero ---- */
    .prism-hero {{
        position: relative; overflow: hidden; border-radius: 18px; padding: 30px 34px;
        border: 1px solid var(--prism-border);
        background:
            radial-gradient(circle at 92% 18%, rgba(245,134,52,0.16), transparent 42%),
            radial-gradient(circle at 70% 100%, rgba(0,152,219,0.16), transparent 45%),
            radial-gradient(circle at 100% 70%, rgba(0,168,90,0.14), transparent 40%),
            var(--prism-surface);
    }}
    .prism-hero::before {{
        content: ""; position: absolute; left: 0; top: 0; bottom: 0; width: 6px;
        background: linear-gradient(180deg, var(--prism-blue), var(--prism-green), var(--prism-orange));
    }}
    .prism-hero img {{ position: absolute; right: 38px; top: 50%; transform: translateY(-50%);
        width: 150px; height: auto; }}
    .prism-wordmark {{ font-size: 0.85rem; font-weight: 700; letter-spacing: 0.42em; color: var(--prism-blue); }}
    .prism-hero h1 {{ font-size: 2rem; font-weight: 700; letter-spacing: -0.5px; margin: 6px 0 6px 0; padding: 0; }}
    .prism-hero p {{ margin: 0; opacity: 0.78; max-width: 640px; }}
    @media (max-width: 760px) {{ .prism-hero img {{ display: none; }} }}

    /* ---- Cards & metrics ---- */
    div[data-testid="stMetric"] {{
        background:
            var(--prism-gradient) top / 100% 3px no-repeat,
            var(--prism-surface);
        border: 1px solid var(--prism-border);
        border-radius: 12px;
        padding: 16px 18px 14px 18px;
    }}
    div[data-testid="stMetricLabel"] p {{ font-size: 0.82rem; opacity: 0.75; }}
    div[data-testid="stAlert"] {{ border-radius: 10px; }}

    .step-card {{
        background: var(--prism-surface);
        border: 1px solid var(--prism-border);
        border-top: 4px solid var(--accent, var(--prism-blue));
        border-radius: 12px;
        padding: 18px 20px;
        height: 100%;
    }}
    .step-card.blue   {{ --accent: var(--prism-blue); }}
    .step-card.green  {{ --accent: var(--prism-green); }}
    .step-card.orange {{ --accent: var(--prism-orange); }}
    .step-card h4 {{ margin: 0 0 6px 0; display: flex; align-items: center; gap: 10px; }}
    .step-card .num {{
        display: inline-flex; align-items: center; justify-content: center;
        width: 26px; height: 26px; border-radius: 50%; font-size: 0.85rem; font-weight: 700;
        color: #fff; background: var(--accent); transform: translateY(-3px);
    }}
    .step-card p {{ margin: 0; opacity: 0.8; font-size: 0.92rem; }}

    /* ---- Sidebar brand ---- */
    .prism-brand {{ display: flex; align-items: center; gap: 12px; padding: 4px 0 2px 0; }}
    .prism-brand img {{ width: 48px; height: auto; flex: none; }}
    .prism-brand .name {{ font-size: 1.35rem; font-weight: 800; letter-spacing: 0.24em; line-height: 1.1; }}
    .prism-brand .tag {{ font-size: 0.68rem; opacity: 0.65; line-height: 1.3; margin-top: 3px; }}
    .prism-product {{ font-size: 0.85rem; font-weight: 600; margin-top: 10px; color: var(--prism-blue); }}
    .prism-sub {{ font-size: 0.75rem; opacity: 0.65; }}
    .prism-rule-sm {{ height: 3px; border-radius: 999px; background: var(--prism-gradient); margin: 12px 0 8px 0; }}
    .prism-footer {{ font-size: 0.68rem; opacity: 0.55; text-align: center; padding-top: 6px; }}

    /* Sidebar navigation: highlight the current page */
    div[data-testid="stSidebar"] label[data-baseweb="radio"] {{
        padding: 5px 8px; border-radius: 8px; border-left: 3px solid transparent;
    }}
    div[data-testid="stSidebar"] label[data-baseweb="radio"]:has(input:checked) {{
        background: rgba(0,152,219,0.12); border-left-color: var(--prism-blue); font-weight: 600;
    }}

    /* ---- Buttons ---- */
    button[data-testid="stBaseButton-primary"],
    .stButton button[kind="primary"],
    .stDownloadButton button[kind="primary"] {{
        background: linear-gradient(135deg, var(--prism-blue), var(--prism-green));
        border: none; color: #fff; font-weight: 600;
    }}
    button[data-testid="stBaseButton-primary"]:hover,
    .stButton button[kind="primary"]:hover,
    .stDownloadButton button[kind="primary"]:hover {{
        filter: brightness(1.08); color: #fff;
    }}
    button[data-testid="stBaseButton-secondary"]:hover,
    .stButton button[kind="secondary"]:hover {{
        border-color: var(--prism-blue); color: var(--prism-blue);
    }}

    /* ---- Tabs ---- */
    button[data-baseweb="tab"][aria-selected="true"] {{ color: var(--prism-blue); }}
    div[data-baseweb="tab-highlight"] {{ background-color: var(--prism-blue); }}

    /* ---- Section headings & dividers ---- */
    h2, h3 {{ letter-spacing: -0.2px; }}
    hr {{ border: none; height: 2px; background: var(--prism-gradient); opacity: 0.35; border-radius: 2px; }}

    /* ---- Status pills ---- */
    .pill {{
        display: inline-block; padding: 2px 10px; border-radius: 999px;
        font-size: 0.78rem; font-weight: 600; margin-left: 6px;
    }}
    .pill-ok   {{ background: rgba(0,168,90,0.16);   color: var(--prism-green); }}
    .pill-warn {{ background: rgba(245,134,52,0.18); color: var(--prism-orange); }}
    .pill-off  {{ background: rgba(128,128,128,0.18); color: #888; }}
    </style>
    """,
    unsafe_allow_html=True,
)


# ==========================================
# CACHED LOADERS / HELPERS
# ==========================================
@st.cache_data(show_spinner=False)
def read_excel_bytes(raw: bytes, all_sheets: bool):
    return pd.read_excel(io.BytesIO(raw), sheet_name=None if all_sheets else 0)


@st.cache_data(show_spinner=False)
def read_template(path: str, all_sheets: bool):
    return pd.read_excel(path, sheet_name=None if all_sheets else 0)


@st.cache_data(show_spinner=False)
def read_file_bytes(path: str):
    with open(path, "rb") as f:
        return f.read()


@st.cache_data(show_spinner=False)
def fit_curve(valuation_date: date):
    """Fit NSS curve once per date. Returns (market_df, parameter dict)."""
    market = date_ibpa(valuation_date)
    c = nss(market)
    params = dict(beta0=c.beta0, beta1=c.beta1, beta2=c.beta2,
                  beta3=c.beta3, tau1=c.tau1, tau2=c.tau2)
    return market, params


def fmt_rp(x) -> str:
    return f"Rp {x:,.0f}"


def fmt_compact(x) -> str:
    """Compact currency for KPI cards (Rp 1.2 B / 340.5 M)."""
    sign = "-" if x < 0 else ""
    a = abs(x)
    for div, suffix in ((1e12, " T"), (1e9, " B"), (1e6, " M"), (1e3, " K")):
        if a >= div:
            return f"{sign}Rp {a / div:,.2f}{suffix}"
    return f"{sign}Rp {a:,.0f}"


def date_tag(d: date) -> str:
    return f"{d.day:02d}-{d.month:02d}-{d.year:04d}"


def build_excel(pol_res: dict, grp_res: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        pol_res["Groups"].to_excel(writer, sheet_name="Groups", index=False)
        grp_res.to_excel(writer, sheet_name="Valuation Table", index=False)
        for sheet in PRODUCT_SHEETS:
            pol_res[sheet].to_excel(writer, sheet_name=sheet, index=False)
    return buf.getvalue()


def validate_policy_workbook(sheets: dict) -> tuple[list[str], list[str]]:
    """Return (errors, warnings) for the policy workbook."""
    errors, warnings = [], []
    missing = [s for s in REQUIRED_SHEETS if s not in sheets]
    if missing:
        errors.append(f"Missing required sheet(s): {', '.join(missing)}")
    for s in PRODUCT_SHEETS:
        if s in sheets:
            df = sheets[s]
            if df.empty:
                warnings.append(f"'{s}' has no policies.")
            elif "Initial FCF" not in df.columns:
                errors.append(f"'{s}' is missing the 'Initial FCF' column.")
    return errors, warnings


def count_pending(sheets: dict) -> int:
    """Policies with no Initial FCF yet (they will be valued as new business)."""
    n = 0
    for s in PRODUCT_SHEETS:
        if s in sheets and "Initial FCF" in sheets[s].columns:
            n += int(sheets[s]["Initial FCF"].isna().sum())
    return n


def go_to(page_name: str):
    st.session_state.page = page_name


def load_adjusted_policies():
    adjustment = st.session_state.adjustment_results
    if adjustment is None:
        return

    st.session_state.policy_df = adjustment["policy_results"]
    st.session_state.policy_source = (
        f"Adjusted at {date_tag(adjustment['valuation_date'])}"
    )
    st.session_state.valuation_results = None
    st.session_state.results_excel = None
    st.session_state.last_run_params = None
    st.session_state.page = PAGES[2]


def pill(label: str, kind: str) -> str:
    return f'<span class="pill pill-{kind}">{label}</span>'


# ==========================================
# SESSION STATE
# ==========================================
defaults = {
    "page": PAGES[0],
    "policy_df": None,
    "life_table_df": None,
    "policy_source": None,
    "life_source": None,
    "valuation_results": None,
    "results_excel": None,
    "last_run_params": None,
    "adjustment_results": None,
}
for k, v in defaults.items():
    st.session_state.setdefault(k, v)

# Load bundled templates as defaults so every page works without visiting the import page first.
if st.session_state.policy_df is None:
    try:
        st.session_state.policy_df = read_template(POLICY_TEMPLATE, True)
        st.session_state.policy_source = "Bundled template"
    except Exception:
        pass
if st.session_state.life_table_df is None:
    try:
        st.session_state.life_table_df = read_template(LIFE_TABLE_TEMPLATE, False)
        st.session_state.life_source = "Bundled template"
    except Exception:
        pass

# ==========================================
# SIDEBAR
# ==========================================
with st.sidebar:
    st.markdown(
        f'''
        <div class="prism-brand">
            <img src="{mark_data_uri()}" alt="PRISM logo">
            <div>
                <div class="name">{PRISM_NAME}</div>
                <div class="tag">{PRISM_TAGLINE}</div>
            </div>
        </div>
        <div class="prism-product">PSAK 117 / IFRS 17</div>
        <div class="prism-sub">General Measurement Approach engine</div>
        <div class="prism-rule-sm"></div>
        ''',
        unsafe_allow_html=True,
    )

    st.radio("Navigate", PAGES, key="page", label_visibility="collapsed")

    st.divider()
    st.markdown("**Valuation settings**")
    val_date = st.date_input("Valuation date", value=date.today(),
                             help="Cash flows are measured up to the end of this date's month.")
    onerous_threshold = st.number_input(
        "Onerous threshold (FCF > X)", value=3000000.0, step=1000.0,
        help="Contracts whose fulfilment cash flows exceed this value are bucketed as onerous.")

    st.divider()
    st.markdown("**Status**")
    has_data = st.session_state.policy_df is not None and st.session_state.life_table_df is not None
    has_results = st.session_state.valuation_results is not None
    st.markdown(
        f"Data {pill('Loaded', 'ok') if has_data else pill('Missing', 'warn')}<br>"
        f"Results {pill('Ready', 'ok') if has_results else pill('Not run', 'off')}",
        unsafe_allow_html=True,
    )

    st.divider()
    st.markdown(
        f'<div class="prism-footer">{PRISM_NAME} · {PRISM_TAGLINE}</div>',
        unsafe_allow_html=True,
    )

page = st.session_state.page


def page_header(title: str, caption: str | None = None):
    """Branded page header: logo mark, title, caption and the tri-colour rule."""
    cap = f'<div class="prism-caption">{caption}</div>' if caption else ""
    st.markdown(
        f'''
        <div class="prism-header">
            <img src="{mark_data_uri()}" alt="">
            <div><div class="prism-title">{title}</div>{cap}</div>
        </div>
        <div class="prism-rule"></div>
        ''',
        unsafe_allow_html=True,
    )


def nav_button(label: str, target: str, primary: bool = False, disabled: bool = False):
    st.button(label, on_click=go_to, args=(target,),
              type="primary" if primary else "secondary", disabled=disabled)


# ==========================================
# HOME
# ==========================================
if page == "Home":
    st.markdown(
        f'''
        <div class="prism-hero">
            <img src="{mark_data_uri()}" alt="PRISM logo">
            <div class="prism-wordmark">{PRISM_NAME}</div>
            <h1>PSAK 117 / IFRS 17 Valuation Workstation</h1>
            <p>Automated liability measurement for traditional life insurance under the
            General Measurement Approach.</p>
        </div>
        ''',
        unsafe_allow_html=True,
    )
    st.write("")

    c1, c2, c3 = st.columns(3)
    c1.markdown(
        '<div class="step-card blue"><h4><span class="num">1</span> Import</h4>'
        "<p>Upload the policy portfolio and mortality table, or start from the bundled templates. "
        "Data is validated before you run anything.</p></div>", unsafe_allow_html=True)
    c2.markdown(
        '<div class="step-card green"><h4><span class="num">2</span> Value</h4>'
        "<p>Probability-weighted cash flows, risk adjustment, profitability bucketing and "
        "locked-rate CSM / loss component roll-forward.</p></div>", unsafe_allow_html=True)
    c3.markdown(
        '<div class="step-card orange"><h4><span class="num">3</span> Review</h4>'
        "<p>Inspect group and policy results, download the Excel audit package, "
        "and explore the executive dashboard.</p></div>", unsafe_allow_html=True)

    st.write("")
    st.subheader("Where you are")
    s1, s2, s3 = st.columns(3)
    s1.metric("Data", "Loaded" if has_data else "Missing",
              st.session_state.policy_source if has_data else None, delta_color="off")
    ibpa_files = len(glob.glob("Scrape PHEI/**/*.xlsx", recursive=True))
    s2.metric("IBPA yield-curve files", f"{ibpa_files:,}")
    s3.metric("Results", "Ready" if has_results else "Not run yet")

    st.write("")
    a, b, _ = st.columns([1.2, 1.2, 3])
    with a:
        if not has_data:
            nav_button("Start: import data →", PAGES[2], primary=True)
        elif not has_results:
            nav_button("Run valuation →", PAGES[4], primary=True)
        else:
            nav_button("View dashboard →", PAGES[6], primary=True)

    st.divider()
    with st.expander("Market data (IBPA yield curves)", expanded=False):
        st.caption("Downloads any yield-curve files you don't already have from the public scraper repository. "
                   "Existing files are never overwritten.")
        if st.button("Update IBPA data"):
            with st.spinner("Downloading latest yield-curve files…"):
                try:
                    download_repo_zip("leonv1602", "scraping-ibpa-data", branch="main",
                                      dest=".", folder="Scrape PHEI")
                    fit_curve.clear()
                    st.success("IBPA data is up to date.")
                except Exception as e:
                    st.warning(f"Couldn't update IBPA data ({type(e).__name__}). Continuing with existing files.")


# ==========================================
# ADJUSTMENT
# ==========================================
elif page == "Adjustment":
    page_header("Experience Adjustment", "Re-state the previous valuation using revised policy assumptions")
    st.write(
        "Upload the previous valuation output and the revised policy input. "
        "The revised policies will be valued through the previous valuation date."
    )

    last_valuation_upload = st.file_uploader(
        "Upload last valuation workbook",
        type=["xlsx"],
        key="adjustment_last_valuation_upload",
        help="Expected sheets include Groups, Valuation Table, Term Life, Whole Life, and Endowment."
    )
    adjusted_upload = st.file_uploader(
        "Upload adjusted policy input workbook",
        type=["xlsx"],
        key="adjustment_policy_upload",
        help="Upload the policy input workbook containing the revised assumptions."
    )

    if st.button("Calculate adjustment at last valuation date", type="primary"):
        if last_valuation_upload is None or adjusted_upload is None:
            st.error("Upload both workbooks before calculating the adjustment.")
        else:
            last_valuation = pd.read_excel(
                io.BytesIO(last_valuation_upload.getvalue()),
                sheet_name=None
            )
            adjusted_input = pd.read_excel(
                io.BytesIO(adjusted_upload.getvalue()),
                sheet_name=None
            )
            required_policy_sheets = {"Term Life", "Whole Life", "Endowment"}

            if "Groups" not in last_valuation:
                st.error("The last valuation workbook must contain a 'Groups' sheet.")
            elif not required_policy_sheets.issubset(adjusted_input):
                missing_sheets = sorted(required_policy_sheets - set(adjusted_input))
                st.error(
                    "The adjusted workbook is missing required policy sheets: "
                    + ", ".join(missing_sheets)
                )
            elif "Valuation Date" not in last_valuation["Groups"]:
                st.error("The last valuation 'Groups' sheet must contain 'Valuation Date'.")
            elif last_valuation["Groups"]["Valuation Date"].dropna().empty:
                st.error("The last valuation 'Groups' sheet has no valuation dates.")
            else:
                previous_groups = last_valuation["Groups"].copy()
                previous_date = pd.to_datetime(
                    previous_groups["Valuation Date"], errors="coerce"
                ).dropna().max()
                if pd.isna(previous_date):
                    st.error("The last valuation 'Groups' sheet has no valid valuation date.")
                else:
                    adjusted_input["Groups"] = previous_groups.iloc[0:0].copy()
                    life_table = st.session_state.life_table_df
                    if life_table is None:
                        life_table = pd.read_excel("Templates/Mortality Table.xlsx")

                    adjusted_policy_results, adjusted_valuation = calculate(
                        adjusted_input,
                        life_table.copy(),
                        onerous_threshold,
                        previous_date
                    )

                    group_columns = [
                        "AggregationCode",
                        "Contractual Service Margin",
                        "Loss Component",
                    ]
                    missing_group_columns = [
                        column for column in group_columns
                        if column not in previous_groups.columns
                        or column not in adjusted_policy_results["Groups"].columns
                    ]
                    if missing_group_columns:
                        st.error(
                            "A Groups sheet is missing required comparison columns: "
                            + ", ".join(missing_group_columns)
                        )
                    else:
                        previous_balances = previous_groups[group_columns].drop_duplicates(
                            "AggregationCode"
                        ).rename(columns={
                            "Contractual Service Margin": "Previous CSM",
                            "Loss Component": "Previous LC",
                        })
                        adjusted_balances = adjusted_policy_results["Groups"][
                            group_columns
                        ].drop_duplicates("AggregationCode").rename(columns={
                            "Contractual Service Margin": "Adjusted CSM",
                            "Loss Component": "Adjusted LC",
                        })
                        adjustment_table = previous_balances.merge(
                            adjusted_balances,
                            on="AggregationCode",
                            how="outer",
                            validate="one_to_one"
                        )
                        balance_columns = [
                            "Previous CSM", "Previous LC", "Adjusted CSM", "Adjusted LC"
                        ]
                        for column in balance_columns:
                            adjustment_table[column] = pd.to_numeric(
                                adjustment_table[column], errors="coerce"
                            ).fillna(0.0)
                        adjustment_table["CSM Adjustment"] = (
                            adjustment_table["Adjusted CSM"]
                            - adjustment_table["Previous CSM"]
                        )
                        adjustment_table["LC Adjustment"] = (
                            adjustment_table["Adjusted LC"]
                            - adjustment_table["Previous LC"]
                        )

                        st.session_state.adjustment_results = {
                            "policy_results": adjusted_policy_results,
                            "group_summary": adjusted_valuation,
                            "adjustments": adjustment_table,
                            "valuation_date": previous_date,
                        }

    adjustment_results = st.session_state.adjustment_results
    if adjustment_results is not None:
        adjustment_date = adjustment_results["valuation_date"]
        st.subheader(
            f"Adjustment at previous valuation date: {adjustment_date:%d-%m-%Y}"
        )
        st.dataframe(adjustment_results["adjustments"], width="stretch")

        adjusted_policy_results = adjustment_results["policy_results"]
        adjusted_excel = io.BytesIO()
        with pd.ExcelWriter(adjusted_excel, engine="openpyxl") as writer:
            adjusted_policy_results["Groups"].to_excel(
                writer, sheet_name="Groups", index=False
            )
            adjustment_results["group_summary"].to_excel(
                writer, sheet_name="Valuation Table", index=False
            )
            for sheet in ("Term Life", "Whole Life", "Endowment"):
                adjusted_policy_results[sheet].to_excel(
                    writer, sheet_name=sheet, index=False
                )

        st.download_button(
            label="Download adjusted workbook at last valuation date",
            data=adjusted_excel.getvalue(),
            file_name=f"Adjusted {adjustment_date:%d-%m-%Y}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_adjusted_valuation"
        )

        st.button(
            "Continue with adjusted policies →",
            type="primary",
            on_click=load_adjusted_policies,
        )


# ==========================================
# 1 · DATA & ASSUMPTIONS
# ==========================================
elif page == PAGES[2]:
    page_header("Data & Assumptions", "Upload your inputs, or keep the bundled templates to try the engine.")

    with st.expander("Need the input templates?", expanded=False):
        d1, d2 = st.columns(2)
        for col, path, label, fname in (
            (d1, POLICY_TEMPLATE, "Policy portfolio template", "Input.xlsx"),
            (d2, LIFE_TABLE_TEMPLATE, "Mortality table template", "Mortality Table.xlsx"),
        ):
            with col:
                try:
                    st.download_button(label, read_file_bytes(path), file_name=fname,
                                       mime=XLSX_MIME, width="stretch")
                except FileNotFoundError:
                    st.error(f"Template not found: `{path}`")

    st.subheader("Upload files")
    u1, u2 = st.columns(2)
    with u1:
        up_pol = st.file_uploader("Policy portfolio (.xlsx)", type=["xlsx"], key="up_pol",
                                  help="Must contain sheets: Term Life, Whole Life, Endowment, Groups.")
        if up_pol is not None:
            try:
                sheets = read_excel_bytes(up_pol.getvalue(), True)
                errs, _ = validate_policy_workbook(sheets)
                if errs:
                    for e in errs:
                        st.error(e)
                else:
                    if st.session_state.policy_source != up_pol.name:
                        st.session_state.valuation_results = None  # inputs changed → results are stale
                        st.session_state.results_excel = None
                    st.session_state.policy_df = sheets
                    st.session_state.policy_source = up_pol.name
            except Exception as e:
                st.error(f"Couldn't read this file: {e}")
    with u2:
        up_life = st.file_uploader("Mortality life table (.xlsx)", type=["xlsx"], key="up_life")
        if up_life is not None:
            try:
                if st.session_state.life_source != up_life.name:
                    st.session_state.valuation_results = None
                    st.session_state.results_excel = None
                st.session_state.life_table_df = read_excel_bytes(up_life.getvalue(), False)
                st.session_state.life_source = up_life.name
            except Exception as e:
                st.error(f"Couldn't read this file: {e}")

    st.subheader("Pre-flight check")
    pol = st.session_state.policy_df
    life = st.session_state.life_table_df

    if pol is None or life is None:
        st.error("Inputs are missing and the bundled templates could not be found. Please upload both files.")
    else:
        errors, warnings = validate_policy_workbook(pol)
        k1, k2, k3, k4 = st.columns(4)
        total_pol = sum(len(pol[s]) for s in PRODUCT_SHEETS if s in pol)
        k1.metric("Policies", f"{total_pol:,}")
        k2.metric("New business to value", f"{count_pending(pol):,}",
                  help="Policies with no Initial FCF yet.")
        k3.metric("Groups", f"{len(pol['Groups']):,}" if "Groups" in pol else "–")
        k4.metric("Mortality table rows", f"{len(life):,}")
        st.caption(f"Policy source: **{st.session_state.policy_source}**  ·  "
                   f"Mortality source: **{st.session_state.life_source}**")

        for e in errors:
            st.error(e)
        for w in warnings:
            st.warning(w)
        if not errors:
            st.success("Inputs look valid and are ready for valuation.")

        tab_pol, tab_life = st.tabs(["Policy data", "Life table"])
        with tab_pol:
            names = list(pol.keys())
            sub = st.tabs(names)
            for t, n in zip(sub, names):
                with t:
                    st.caption(f"{len(pol[n]):,} rows × {pol[n].shape[1]} columns")
                    st.dataframe(pol[n], width="stretch", hide_index=True)
        with tab_life:
            st.dataframe(life, width="stretch", hide_index=True)

        if not errors:
            nav_button("Continue to yield curve →", PAGES[3], primary=True)

# ==========================================
# 2 · YIELD CURVE
# ==========================================
elif page == PAGES[3]:
    page_header("Yield Curve Inspector", "Nelson-Siegel-Svensson zero-coupon spot curve calibrated to IBPA market data")
    st.markdown(f"**Valuation date:** `{val_date}`")

    try:
        with st.spinner("Calibrating curve…"):
            market, p = fit_curve(val_date)
    except FileNotFoundError as e:
        st.error(str(e))
        st.info("Use **Home → Market data → Update IBPA data** to download the latest curves, "
                "or choose an earlier valuation date in the sidebar.")
        st.stop()
    except Exception as e:
        st.error(f"Curve calibration failed: {e}")
        st.stop()

    cols = st.columns(6)
    for col, (label, key, f) in zip(cols, [
        ("β₀ Level", "beta0", ".4f"), ("β₁ Slope", "beta1", ".4f"),
        ("β₂ Curvature 1", "beta2", ".4f"), ("β₃ Curvature 2", "beta3", ".4f"),
        ("τ₁ Scale 1", "tau1", ".2f"), ("τ₂ Scale 2", "tau2", ".2f"),
    ]):
        col.metric(label, format(p[key], f))

    max_t = st.slider("Maximum tenor (years)", 5, 100, 50, step=5)
    tenors = np.linspace(0.1, max_t, 300)
    func = NelsonSiegelSvenssonCurve(p["beta0"], p["beta1"], p["beta2"], p["beta3"], p["tau1"], p["tau2"])
    rates = [func(t) * 100 for t in tenors]

    fig = go.Figure()
    fig.add_trace(go.Scatter(x=tenors, y=rates, mode="lines", name="NSS fitted curve",
                             line=dict(color=PRISM_BLUE, width=3)))
    obs = market[market["Tenor Year"] <= max_t]
    fig.add_trace(go.Scatter(x=obs["Tenor Year"], y=obs["Spot-Rate"] * 100, mode="markers",
                             name="IBPA observed", marker=dict(color=PRISM_ORANGE, size=7)))
    prism_layout(
        fig, 460,
        title="Zero-coupon spot rate S(t)",
        xaxis_title="Tenor (years)", yaxis_title="Annual spot rate (%)",
        hovermode="x unified",
        legend=dict(orientation="h", y=1.1, x=0),
    )
    st.plotly_chart(fig, width="stretch")

    with st.expander("Market data used"):
        st.dataframe(market, width="stretch", hide_index=True)

    nav_button("Continue to valuation →", PAGES[4], primary=True)

# ==========================================
# 3 · RUN VALUATION
# ==========================================
elif page == PAGES[4]:
    page_header("Run Valuation", "Batch valuation across all imported policy cohorts")

    pol = st.session_state.policy_df
    life = st.session_state.life_table_df
    errors = validate_policy_workbook(pol)[0] if pol is not None else ["No policy data loaded."]
    if life is None:
        errors.append("No mortality table loaded.")

    st.subheader("Run summary")
    r1, r2, r3 = st.columns(3)
    r1.metric("Valuation date", val_date.strftime("%d %b %Y"))
    r2.metric("Onerous threshold", f"{onerous_threshold:,.0f}")
    r3.metric("New business to value", f"{count_pending(pol):,}" if pol is not None else "–")
    st.caption(f"Policy source: **{st.session_state.policy_source}**  ·  "
               f"Mortality source: **{st.session_state.life_source}**")

    for e in errors:
        st.error(e)

    current_params = (val_date, onerous_threshold, st.session_state.policy_source, st.session_state.life_source)
    if has_results and st.session_state.last_run_params != current_params:
        st.warning("Settings or inputs have changed since the last run. Re-run to refresh the results.")

    if st.button("Run valuation", type="primary", disabled=bool(errors)):
        try:
            with st.status("Running PSAK 117 valuation…", expanded=True) as status:
                st.write("1 · Reading contracts and mortality table")
                # calculate() mutates its input, so give it a private copy. Re-runs then start clean.
                pol_copy = {k: v.copy() for k, v in pol.items()}
                st.write("2 · Probability-weighted cash flows and risk adjustment")
                st.write("3 · Profitability bucketing and grouping")
                st.write("4 · CSM and loss component roll-forward")
                pol_res, grp_res = calculate(pol_copy, life.copy(), onerous_threshold, val_date)

                st.write("5 · Building Excel package")
                excel_bytes = build_excel(pol_res, grp_res)

                archive_note = ""
                try:
                    folder = os.path.join("Valuation", date_tag(val_date))
                    os.makedirs(folder, exist_ok=True)
                    with open(os.path.join(folder, f"Output {date_tag(val_date)}.xlsx"), "wb") as f:
                        f.write(excel_bytes)
                    archive_note = f" Archived to `{folder}`."
                except OSError as e:
                    archive_note = f" (Couldn't archive to disk: {e})"

                st.session_state.valuation_results = {"policy_results": pol_res, "group_summary": grp_res}
                st.session_state.results_excel = excel_bytes
                st.session_state.last_run_params = current_params
                status.update(label="Valuation complete", state="complete", expanded=False)
            st.success(f"Valuation finished.{archive_note}")
        except Exception as e:
            st.error(f"Valuation failed: {type(e).__name__}: {e}")
            with st.expander("Technical details"):
                st.code(traceback.format_exc())

    if st.session_state.valuation_results is not None:
        g = st.session_state.valuation_results["group_summary"]
        st.divider()
        st.subheader("Latest result")
        q1, q2, q3 = st.columns(3)
        q1.metric("Groups valued", f"{len(g):,}")
        q2.metric("Closing CSM", fmt_compact(g["Contractual Service Margin"].sum()))
        q3.metric("Closing LRC", fmt_compact(g["Liability for Remaining Coverage"].sum()))
        c1, c2, _ = st.columns([1.2, 1.2, 3])
        with c1:
            nav_button("View results →", PAGES[5], primary=True)
        with c2:
            nav_button("Open dashboard →", PAGES[6])

# ==========================================
# 4 · RESULTS & EXPORT
# ==========================================
elif page == PAGES[5]:
    page_header("Results & Export", "Group aggregation, policy detail and the Excel audit package")

    if not has_results:
        st.info("No results yet. Run the valuation first.")
        nav_button("Go to Run Valuation →", PAGES[4], primary=True)
    else:
        pol_res = st.session_state.valuation_results["policy_results"]
        grp_res = st.session_state.valuation_results["group_summary"]

        top_l, top_r = st.columns([3, 1])
        with top_l:
            st.caption(f"Valuation date: **{val_date}**")
        with top_r:
            st.download_button("Download Excel package",
                               data=st.session_state.results_excel,
                               file_name=f"Output {date_tag(val_date)}.xlsx",
                               mime=XLSX_MIME, type="primary", width="stretch")

        tab1, tab2 = st.tabs(["Group summary", "Policy detail"])
        with tab1:
            st.markdown("##### IFRS 17 group aggregation")
            query = st.text_input("Filter groups", placeholder="Type part of an aggregation code…",
                                  label_visibility="collapsed")
            view = grp_res
            if query:
                view = grp_res[grp_res["AggregationCode"].astype(str).str.contains(query, case=False, na=False)]
            st.dataframe(view, width="stretch", hide_index=True)
            st.caption(f"{len(view):,} of {len(grp_res):,} groups")

        with tab2:
            names = [n for n in pol_res.keys()]
            sub = st.tabs(names)
            for t, n in zip(sub, names):
                with t:
                    st.caption(f"{len(pol_res[n]):,} rows")
                    st.dataframe(pol_res[n], width="stretch", hide_index=True)

# ==========================================
# 5 · DASHBOARD
# ==========================================
elif page == PAGES[6]:
    page_header("Executive Dashboard", "Accounting analytics for the latest valuation run")

    if not has_results:
        st.info("No results yet. Run the valuation first.")
        nav_button("Go to Run Valuation →", PAGES[4], primary=True)
    else:
        pol_res = st.session_state.valuation_results["policy_results"]
        grp_res = st.session_state.valuation_results["group_summary"]

        tot_pnl = grp_res["PnL"].sum()
        tot_exp_red = grp_res["Expense Reduction"].sum()
        tot_lrc = grp_res["Liability for Remaining Coverage"].sum()
        tot_csm = grp_res["Contractual Service Margin"].sum()
        tot_lc = grp_res["Loss Component"].sum()

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Recognised PnL (CSM release)", fmt_compact(tot_pnl), help=fmt_rp(tot_pnl))
        m2.metric("Expense reduction (LC release)", fmt_compact(tot_exp_red), help=fmt_rp(tot_exp_red))
        m3.metric("Closing LRC", fmt_compact(tot_lrc), help=fmt_rp(tot_lrc))
        m4.metric("Closing CSM", fmt_compact(tot_csm), help=fmt_rp(tot_csm))

        if abs(tot_lc) > 0:
            st.warning(f"Onerous groups are present: closing loss component of {fmt_compact(abs(tot_lc))}.")

        st.write("")

        # ---- Prepare data ----
        policy_data = pd.concat(
            [pol_res[s] for s in PRODUCT_SHEETS if s in pol_res], ignore_index=True)
        if not policy_data.empty and "AggregationCode" in policy_data:
            policy_data["Profitability Bucket"] = (
                policy_data["AggregationCode"].astype("string").str[-1].map(BUCKET_LABELS))
            bucket_counts = (policy_data.dropna(subset=["Profitability Bucket"])
                             .groupby("Profitability Bucket").size()
                             .rename("Policy Count").reset_index())
        else:
            bucket_counts = pd.DataFrame(columns=["Profitability Bucket", "Policy Count"])

        group_data = grp_res.copy()

        # ---- Charts ----
        c1, c2 = st.columns(2)
        with c1:
            st.markdown("##### Policies by profitability bucket")
            if bucket_counts.empty:
                st.info("No aggregation codes available for this breakdown.")
            else:
                fig_pie = px.pie(bucket_counts, names="Profitability Bucket", values="Policy Count",
                                 hole=0.5, color="Profitability Bucket",
                                 color_discrete_map=BUCKET_COLORS)
                fig_pie.update_traces(textinfo="percent+value")
                prism_layout(fig_pie, 420,
                             legend=dict(orientation="h", y=-0.1),
                             margin=dict(t=10, b=10))
                st.plotly_chart(fig_pie, width="stretch")

        with c2:
            st.markdown("##### Closing CSM and loss component by group")
            need = {"AggregationCode", "Contractual Service Margin", "Loss Component"}
            if group_data.empty or not need.issubset(group_data.columns):
                st.info("No group results available for this chart.")
            else:
                chart = group_data[["AggregationCode", "Contractual Service Margin", "Loss Component"]].copy()
                chart["Loss Component"] = -chart["Loss Component"].abs()
                chart = chart.melt(id_vars="AggregationCode", var_name="Component", value_name="Balance")
                fig_bar = px.bar(chart, x="AggregationCode", y="Balance", color="Component",
                                 barmode="group", template="plotly_white",
                                 color_discrete_map={"Contractual Service Margin": PRISM_BLUE,
                                                     "Loss Component": PRISM_ORANGE})
                fig_bar.update_yaxes(title="Balance (LC shown negative)")
                fig_bar.update_xaxes(title=None, tickangle=-45)
                prism_layout(fig_bar, 420, margin=dict(t=10, b=10),
                             legend=dict(orientation="h", y=1.1, x=0, title=None))
                st.plotly_chart(fig_bar, width="stretch")

        st.markdown("##### Profit recognised by group")
        if "PnL" in group_data.columns and not group_data.empty:
            top = group_data.sort_values("PnL", ascending=False)
            fig_pnl = px.bar(top, x="AggregationCode", y="PnL", template="plotly_white",
                             color_discrete_sequence=[PRISM_GREEN])
            fig_pnl.update_xaxes(title=None, tickangle=-45)
            prism_layout(fig_pnl, 360, margin=dict(t=10, b=10))
            st.plotly_chart(fig_pnl, width="stretch")

        with st.expander("Group valuation table"):
            st.dataframe(grp_res, width="stretch", hide_index=True)

        st.download_button("Download Excel package", data=st.session_state.results_excel,
                           file_name=f"Output {date_tag(val_date)}.xlsx", mime=XLSX_MIME)
