
import streamlit as st
st.write("TEST: The dashboard code is running!")
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
import plotly.io as pio

from pathlib import Path
from datetime import datetime
from html import escape


# ============================================================
# 1. PAGE CONFIGURATION
# ============================================================

st.set_page_config(
    page_title="Ghurki | Department Performance",
    page_icon="🏥",
    layout="wide",
    initial_sidebar_state="expanded"
)

NAVY = "#142D40"
TEAL = "#087F83"
LIGHT_TEAL = "#E8F4F3"
BACKGROUND = "#F4F7FA"
WHITE = "#FFFFFF"
SLATE = "#64748B"
BORDER = "#DFE6EC"
AMBER = "#B58936"
RED = "#B94A48"
MUTED = "#94A3B8"

COLORS = [
    TEAL,
    NAVY,
    AMBER,
    "#7198AA",
    "#91B9B6",
    "#A9B6C5"
]

DATA_FILE = (
    Path(__file__).resolve().parent
    / "OPD_Dashboard_Data_Ghurki_v2.xlsx"
)


# ============================================================
# 2. VISUAL STYLING
# ============================================================

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', sans-serif;
    }

    .stApp {
        background-color: #F4F7FA;
    }

    .block-container {
        max-width: 1550px;
        padding-top: 2rem;
        padding-bottom: 2rem;
    }

    h1, h2, h3 {
        color: #142D40;
        letter-spacing: -0.025em;
    }

    [data-testid="stSidebar"] {
        background-color: #FFFFFF;
        border-right: 1px solid #DFE6EC;
    }

    .hospital-header {
        background: linear-gradient(115deg, #142D40, #204A5D);
        border-radius: 14px;
        padding: 30px 34px;
        margin-bottom: 22px;
        color: white;
    }

    .header-eyebrow {
        font-size: 11px;
        font-weight: 700;
        letter-spacing: 2px;
        color: #A7D8D7;
        margin-bottom: 10px;
    }

    .header-title {
        font-size: 30px;
        font-weight: 750;
        line-height: 1.25;
        margin-bottom: 8px;
        color: white;
    }

    .header-subtitle {
        font-size: 14px;
        color: #D3E2E9;
        line-height: 1.6;
    }

    .header-tag {
        display: inline-block;
        margin-top: 16px;
        padding: 6px 12px;
        border-radius: 6px;
        background: rgba(255,255,255,0.12);
        font-size: 11px;
        color: #DCEEEE;
    }

    .section-heading {
        font-size: 21px;
        font-weight: 700;
        color: #142D40;
        margin-top: 22px;
        margin-bottom: 4px;
    }

    .section-description {
        color: #64748B;
        font-size: 13px;
        line-height: 1.6;
        margin-bottom: 18px;
    }

    .metric-card {
        background: white;
        border: 1px solid #DFE6EC;
        border-radius: 11px;
        padding: 19px 18px;
        min-height: 175px;
        margin-bottom: 12px;
        box-shadow: 0 2px 5px rgba(20,45,64,0.025);
    }

    .metric-label {
        font-size: 12px;
        font-weight: 600;
        color: #64748B;
        line-height: 1.4;
        min-height: 34px;
    }

    .metric-value {
        color: #142D40;
        font-size: 30px;
        font-weight: 750;
        letter-spacing: -1px;
        margin: 8px 0;
        line-height: 1.15;
    }

    .metric-detail {
        font-size: 11px;
        color: #64748B;
        line-height: 1.5;
        margin-top: 9px;
    }

    .metric-status {
        display: inline-block;
        font-size: 10px;
        font-weight: 650;
        border-radius: 4px;
        padding: 4px 7px;
    }

    .status-sample {
        color: #087F83;
        background: #E8F4F3;
    }

    .status-reported {
        color: #426B85;
        background: #EAF1F6;
    }

    .status-limited {
        color: #926A22;
        background: #FAF2DF;
    }

    .status-unavailable {
        color: #A43F3D;
        background: #FBECEC;
    }

    .insight-card {
        background: white;
        border: 1px solid #DFE6EC;
        border-left: 4px solid #087F83;
        border-radius: 8px;
        padding: 16px 18px;
        margin-bottom: 12px;
    }

    .insight-title {
        font-size: 14px;
        font-weight: 700;
        color: #142D40;
        margin-bottom: 6px;
    }

    .insight-body {
        font-size: 13px;
        color: #64748B;
        line-height: 1.65;
    }

    .sidebar-brand {
        font-size: 23px;
        font-weight: 750;
        color: #142D40;
        margin-bottom: 4px;
    }

    .sidebar-subtitle {
        font-size: 12px;
        color: #64748B;
        line-height: 1.6;
        margin-bottom: 20px;
    }

    .stTabs [data-baseweb="tab-list"] {
        gap: 22px;
        border-bottom: 1px solid #DFE6EC;
    }

    .stTabs [data-baseweb="tab"] {
        font-size: 14px;
        font-weight: 600;
        padding: 12px 5px;
    }

    .stTabs [aria-selected="true"] {
        color: #087F83;
    }

    [data-testid="stExpander"] {
        background: white;
        border: 1px solid #DFE6EC;
        border-radius: 8px;
    }

    [data-testid="stPlotlyChart"] {
        background: white;
        border: 1px solid #DFE6EC;
        border-radius: 11px;
        padding: 8px;
    }

    .dashboard-footer {
        border-top: 1px solid #DFE6EC;
        margin-top: 35px;
        padding-top: 18px;
        font-size: 11px;
        color: #64748B;
        line-height: 1.8;
    }

    </style>
    """,
    unsafe_allow_html=True
)


# ============================================================
# 3. REUSABLE UI COMPONENTS
# ============================================================

def render_html(content):
    cleaned = "".join(
        line.strip()
        for line in content.splitlines()
        if line.strip()
    )
    st.markdown(cleaned, unsafe_allow_html=True)


def section(title, description=""):
    render_html(
        f"""
        <div class="section-heading">
            {escape(str(title))}
        </div>
        <div class="section-description">
            {escape(str(description))}
        </div>
        """
    )


def metric_card(label, value, detail, status="Sample-based"):
    status_map = {
        "Sample-based": "status-sample",
        "Hospital-reported": "status-reported",
        "Indicative only": "status-limited",
        "Limited evidence": "status-limited",
        "Review required": "status-limited",
        "Unavailable": "status-unavailable"
    }

    status_class = status_map.get(
        status,
        "status-sample"
    )

    render_html(
        f"""
        <div class="metric-card">
            <div class="metric-label">
                {escape(str(label))}
            </div>
            <div class="metric-value">
                {escape(str(value))}
            </div>
            <span class="metric-status {status_class}">
                {escape(str(status))}
            </span>
            <div class="metric-detail">
                {escape(str(detail))}
            </div>
        </div>
        """
    )


def insight(title, body, color=TEAL):
    render_html(
        f"""
        <div class="insight-card"
             style="border-left-color:{color};">
            <div class="insight-title">
                {escape(str(title))}
            </div>
            <div class="insight-body">
                {escape(str(body))}
            </div>
        </div>
        """
    )


def fmt(value, decimals=1, suffix=""):
    if pd.isna(value):
        return "N/A"
    return f"{value:,.{decimals}f}{suffix}"


def percent(numerator, denominator):
    if denominator == 0:
        return np.nan
    return numerator / denominator * 100


def valid_duration(series):
    series = pd.to_numeric(series, errors="coerce")
    return series.where(series >= 0)


def present(series):
    missing_tokens = {
        "",
        "nan",
        "none",
        "n/a",
        "not recorded",
        "not available",
        "unknown"
    }

    return (
        series.notna()
        & ~series.astype(str)
        .str.strip()
        .str.lower()
        .isin(missing_tokens)
    )


def parse_datetime(series):
    return pd.to_datetime(series, errors="coerce")


def filter_dates(df, column, start, end):
    return df.loc[
        df[column].notna()
        & (df[column].dt.date >= start)
        & (df[column].dt.date <= end)
    ].copy()


# ============================================================
# 4. PLOTLY CONFIGURATION
# ============================================================

pio.templates["hospital"] = go.layout.Template(
    layout=go.Layout(
        font=dict(
            family="Inter, Arial, sans-serif",
            size=12,
            color=NAVY
        ),
        paper_bgcolor=WHITE,
        plot_bgcolor=WHITE,
        colorway=COLORS,
        hoverlabel=dict(
            bgcolor=WHITE,
            font_color=NAVY
        ),
        xaxis=dict(
            gridcolor="#EDF1F5",
            zeroline=False,
            showline=False
        ),
        yaxis=dict(
            gridcolor="#EDF1F5",
            zeroline=False,
            showline=False
        ),
        legend=dict(
            orientation="h",
            y=-0.2
        )
    )
)

pio.templates.default = "hospital"


def show_chart(fig, height=350):
    fig.update_layout(
        height=height,
        margin=dict(l=25, r=25, t=55, b=45),
        title_font=dict(size=15, color=NAVY),
        hovermode="closest"
    )

    st.plotly_chart(
        fig,
        use_container_width=True,
        config={
            "displaylogo": False,
            "modeBarButtonsToRemove": [
                "lasso2d",
                "select2d"
            ]
        }
    )


def empty_chart(message="No observations in the selected period."):
    st.info(message)


# ============================================================
# 5. LOAD AND CLEAN DATA
# ============================================================

@st.cache_data(show_spinner=False)
def load_data(file_path, modified_time):

    admissions = pd.read_excel(
        file_path,
        sheet_name="Admissions"
    )

    opd = pd.read_excel(
        file_path,
        sheet_name="OPD Visits"
    )

    diagnostics = pd.read_excel(
        file_path,
        sheet_name="Lab & Radiology TAT"
    )

    department = pd.read_excel(
        file_path,
        sheet_name="Department Figures",
        header=2
    )

    # Keep genuine numbered records only.
    # This removes the blank and explanatory rows
    # from the diagnostic worksheet.

    admissions = admissions.loc[
        pd.to_numeric(
            admissions["#"],
            errors="coerce"
        ).notna()
    ].copy()

    opd = opd.loc[
        pd.to_numeric(
            opd["#"],
            errors="coerce"
        ).notna()
    ].copy()

    diagnostics = diagnostics.loc[
        pd.to_numeric(
            diagnostics["#"],
            errors="coerce"
        ).notna()
        & present(diagnostics["Test"])
    ].copy()

    # Internal record labels.
    # Original patient identifiers are never displayed.

    admissions["Record"] = (
        "A-" + admissions["#"].astype(int).astype(str)
    )

    opd["Record"] = (
        "O-" + opd["#"].astype(int).astype(str)
    )

    diagnostics["Record"] = (
        "D-" + diagnostics["#"].astype(int).astype(str)
    )

    # --------------------------------------------------------
    # Admissions
    # --------------------------------------------------------

    admissions["Admission Date/Time"] = parse_datetime(
        admissions["Admission Date/Time"]
    )

    admissions["Discharge Date/Time"] = parse_datetime(
        admissions["Discharge Date/Time"]
    )

    admissions["LOS Days"] = valid_duration(
        (
            admissions["Discharge Date/Time"]
            - admissions["Admission Date/Time"]
        ).dt.total_seconds() / 86400
    )

    admissions["Recorded Type"] = (
        admissions["Admission Type"]
        .fillna("Not recorded")
        .astype(str)
        .str.strip()
        .str.title()
    )

    admissions["Diagnosis Group"] = (
        admissions["Diagnosis Category"]
        .fillna("Unclassified")
        .astype(str)
        .str.strip()
        .replace("", "Unclassified")
    )

    admissions["Outcome"] = (
        admissions["Discharge Status"]
        .fillna("Not recorded")
        .astype(str)
        .str.strip()
        .str.title()
    )

    admissions["Admission Date"] = (
        admissions["Admission Date/Time"]
        .dt.normalize()
    )

    admissions["Admission Hour"] = (
        admissions["Admission Date/Time"].dt.hour
    )

    admissions["Weekday"] = (
        admissions["Admission Date/Time"]
        .dt.day_name()
    )

    admissions["Month"] = (
        admissions["Admission Date/Time"]
        .dt.to_period("M")
        .astype(str)
    )

    # Identify elective records with explicit
    # emergency-room origin in the notes.
    # These are review flags, not confirmed errors.

    notes = (
        admissions["Notes"]
        .fillna("")
        .astype(str)
    )

    er_origin = notes.str.contains(
        r"\bER\b|emergency room|emergency department",
        case=False,
        regex=True,
        na=False
    )

    admissions["Documented Conflict"] = (
        admissions["Recorded Type"].eq("Elective")
        & er_origin
    )

    # After-hours definition from the case study:
    # 19:00 to before 08:00.

    admissions["After Hours"] = (
        (admissions["Admission Hour"] >= 19)
        | (admissions["Admission Hour"] < 8)
    )

    admissions["After-hours Elective"] = (
        admissions["After Hours"]
        & admissions["Recorded Type"].eq("Elective")
    )

    admissions["Any Review Flag"] = (
        admissions["Documented Conflict"]
        | admissions["After-hours Elective"]
    )

    # --------------------------------------------------------
    # OPD
    # --------------------------------------------------------

    opd["OPD Date/Time"] = parse_datetime(
        opd["OPD Date/Time"]
    )

    opd["Matched Admission Date/Time"] = parse_datetime(
        opd["Matched Admission Date/Time"]
    )

    opd["OPD Date"] = (
        opd["OPD Date/Time"].dt.normalize()
    )

    opd["Proxy Hours"] = valid_duration(
        (
            opd["Matched Admission Date/Time"]
            - opd["OPD Date/Time"]
        ).dt.total_seconds() / 3600
    )

    opd["Matched"] = opd["Proxy Hours"].notna()

    # --------------------------------------------------------
    # Diagnostics
    # --------------------------------------------------------

    for column in [
        "Requested",
        "Specimen Received / Performed",
        "Reported"
    ]:
        diagnostics[column] = parse_datetime(
            diagnostics[column]
        )

    diagnostics["Request to Procedure"] = valid_duration(
        (
            diagnostics["Specimen Received / Performed"]
            - diagnostics["Requested"]
        ).dt.total_seconds() / 3600
    )

    diagnostics["Procedure to Report"] = valid_duration(
        (
            diagnostics["Reported"]
            - diagnostics["Specimen Received / Performed"]
        ).dt.total_seconds() / 3600
    )

    diagnostics["Total Hours"] = valid_duration(
        (
            diagnostics["Reported"]
            - diagnostics["Requested"]
        ).dt.total_seconds() / 3600
    )

    diagnostics["Service"] = np.where(
        diagnostics["Department"]
        .astype(str)
        .str.contains(
            "Radiology",
            case=False,
            na=False
        ),
        "Radiology",
        "Laboratory"
    )

    # --------------------------------------------------------
    # Hospital-reported departmental figures
    # --------------------------------------------------------

    department["Value"] = pd.to_numeric(
        department["Value"],
        errors="coerce"
    )

    figures = (
        department.dropna(subset=["Metric", "Value"])
        .set_index("Metric")["Value"]
        .to_dict()
    )

    return admissions, opd, diagnostics, figures


if not DATA_FILE.exists():
    st.error(
        "The Excel workbook could not be found. "
        "Place OPD_Dashboard_Data_Ghurki_v2.xlsx "
        "in the same folder as app.py."
    )
    st.stop()


try:
    admissions_all, opd_all, diagnostics_all, figures = load_data(
        str(DATA_FILE),
        DATA_FILE.stat().st_mtime
    )
except Exception as error:
    st.error("The workbook could not be loaded.")
    st.exception(error)
    st.stop()


# ============================================================
# 6. HOSPITAL-REPORTED FIGURES
# ============================================================

beds = figures.get(
    "Beds in Gastro ward",
    np.nan
)

reported_census = figures.get(
    "Average patients staying in Gastro ward",
    np.nan
)

reported_opd = figures.get(
    "Average OPD patients per day",
    np.nan
)

opd_days = figures.get(
    "Gastro OPD days per week",
    np.nan
)

endoscopies = figures.get(
    "Average endoscopies per week",
    np.nan
)

reported_occupancy = (
    reported_census / beds * 100
    if pd.notna(beds) and beds > 0
    else np.nan
)

vacant_beds = beds - reported_census

estimated_weekly_opd = reported_opd * opd_days


# ============================================================
# 7. SIDEBAR AND FILTERS
# ============================================================

all_dates = pd.concat(
    [
        admissions_all["Admission Date/Time"],
        opd_all["OPD Date/Time"],
        diagnostics_all["Requested"]
    ],
    ignore_index=True
).dropna()

if all_dates.empty:
    st.error("No valid dates are available in the workbook.")
    st.stop()

minimum_date = all_dates.min().date()
maximum_date = all_dates.max().date()


with st.sidebar:

    render_html(
        """
        <div class="sidebar-brand">GTTH</div>
        <div class="sidebar-subtitle">
            Gastroenterology Department<br>
            Management Reporting Prototype
        </div>
        """
    )

    st.markdown("### Reporting filters")

    selected_dates = st.date_input(
        "Reporting period",
        value=(minimum_date, maximum_date),
        min_value=minimum_date,
        max_value=maximum_date
    )

    if isinstance(selected_dates, (tuple, list)):
        if len(selected_dates) == 2:
            start_date, end_date = selected_dates
        else:
            start_date = selected_dates[0]
            end_date = selected_dates[0]
    else:
        start_date = selected_dates
        end_date = selected_dates

    available_types = sorted(
        admissions_all["Recorded Type"]
        .dropna()
        .unique()
        .tolist()
    )

    selected_types = st.multiselect(
        "Recorded admission type",
        options=available_types,
        default=available_types
    )

    available_diagnoses = sorted(
        admissions_all["Diagnosis Group"]
        .dropna()
        .unique()
        .tolist()
    )

    selected_diagnoses = st.multiselect(
        "Diagnosis category",
        options=available_diagnoses,
        default=available_diagnoses
    )

    st.caption(
        "Date filters apply to all three record sets. "
        "Admission type and diagnosis filters apply "
        "only to inpatient records."
    )

    st.divider()

    st.markdown("### Data source")

    st.caption(
        "Photographed discharge summaries, OPD "
        "prescriptions, investigation reports and "
        "handwritten departmental figures."
    )

    st.caption(
        "Departmental figures received 27 November 2026. "
        "Reported averages have no specified measurement period."
    )

    if st.button(
        "Refresh workbook",
        use_container_width=True
    ):
        st.cache_data.clear()
        st.rerun()

    st.divider()

    st.markdown("### Prototype status")

    st.warning(
        "Historical documentary sample. "
        "Not connected to the live hospital HMIS."
    )

    st.caption(
        "No patient MR numbers, admission identifiers "
        "or clinical notes are displayed."
    )


admissions = filter_dates(
    admissions_all,
    "Admission Date/Time",
    start_date,
    end_date
)

admissions = admissions.loc[
    admissions["Recorded Type"].isin(selected_types)
    & admissions["Diagnosis Group"].isin(selected_diagnoses)
].copy()

opd = filter_dates(
    opd_all,
    "OPD Date/Time",
    start_date,
    end_date
)

diagnostics = filter_dates(
    diagnostics_all,
    "Requested",
    start_date,
    end_date
)


# ============================================================
# 8. KPI CALCULATIONS
# ============================================================

admission_count = len(admissions)

elective_count = int(
    admissions["Recorded Type"].eq("Elective").sum()
)

emergency_count = int(
    admissions["Recorded Type"].eq("Emergency").sum()
)

elective_pct = percent(
    elective_count,
    admission_count
)

emergency_pct = percent(
    emergency_count,
    admission_count
)

conflict_count = int(
    admissions["Documented Conflict"].sum()
)

after_hours_count = int(
    admissions["After-hours Elective"].sum()
)

review_count = int(
    admissions["Any Review Flag"].sum()
)

conflict_pct = percent(
    conflict_count,
    admission_count
)

after_hours_pct = percent(
    after_hours_count,
    admission_count
)

after_hours_elective_pct = percent(after_hours_count, elective_count)

los_values = admissions["LOS Days"].dropna()

average_los = los_values.mean()
median_los = los_values.median()

known_outcomes = admissions.loc[
    admissions["Outcome"].ne("Not Recorded")
]

improved_count = int(
    known_outcomes["Outcome"].eq("Improved").sum()
)

improved_pct = percent(
    improved_count,
    len(known_outcomes)
)

opd_count = len(opd)

matched_opd = opd.loc[
    opd["Proxy Hours"].notna()
].copy()

matched_count = len(matched_opd)

proxy_mean = matched_opd["Proxy Hours"].mean()
proxy_median = matched_opd["Proxy Hours"].median()
proxy_min = matched_opd["Proxy Hours"].min()
proxy_max = matched_opd["Proxy Hours"].max()

diagnostic_count = len(diagnostics)

diagnostic_patients = diagnostics["MR No"].nunique()

laboratory = diagnostics.loc[
    diagnostics["Service"].eq("Laboratory")
]

radiology = diagnostics.loc[
    diagnostics["Service"].eq("Radiology")
]


# ============================================================
# 9. DATA COMPLETENESS METHODOLOGY
# ============================================================

def completeness_table(adm, outpatient, diag):

    rows = []

    def add(domain, field, completed, expected):
        rows.append({
            "Domain": domain,
            "Required field": field,
            "Completed": int(completed),
            "Expected": int(expected),
            "Completeness (%)": percent(
                completed,
                expected
            )
        })

    # Admissions:
    # The source field is unavailable as a dedicated field.
    # Admission type is assessed separately.

    add(
        "Admissions",
        "Admission episode identifier",
        present(adm["Admission No"]).sum(),
        len(adm)
    )

    add(
        "Admissions",
        "Admission timestamp",
        adm["Admission Date/Time"].notna().sum(),
        len(adm)
    )

    add(
        "Admissions",
        "Discharge timestamp",
        adm["Discharge Date/Time"].notna().sum(),
        len(adm)
    )

    add(
        "Admissions",
        "Recorded admission type",
        present(adm["Admission Type"]).sum(),
        len(adm)
    )

    add(
        "Admissions",
        "Discharge outcome",
        present(adm["Discharge Status"]).sum(),
        len(adm)
    )

    add(
        "Admissions",
        "Dedicated admission source",
        0,
        len(adm)
    )

    # OPD:
    # Prescription time exists but does not replace
    # registration or consultation-start timestamps.

    add(
        "OPD",
        "Prescription timestamp",
        outpatient["OPD Date/Time"].notna().sum(),
        len(outpatient)
    )

    add(
        "OPD",
        "Unique OPD encounter identifier",
        0,
        len(outpatient)
    )

    add(
        "OPD",
        "Registration / queue-entry timestamp",
        0,
        len(outpatient)
    )

    add(
        "OPD",
        "Consultation-start timestamp",
        0,
        len(outpatient)
    )

    # Decision and ward-arrival timestamps are expected
    # for prescriptions with a documented admission disposition.

    admission_disposition = (
        outpatient["Disposition"]
        .fillna("")
        .astype(str)
        .str.contains(
            r"\badmit",
            case=False,
            regex=True
        )
    )

    expected_admission_records = int(
        admission_disposition.sum()
    )

    add(
        "OPD",
        "Admission-decision timestamp",
        0,
        expected_admission_records
    )

    add(
        "OPD",
        "Validated ward-arrival timestamp",
        0,
        expected_admission_records
    )

    # Diagnostics:
    # Recorded report time is not assumed to be
    # a formally verified report timestamp.

    add(
        "Diagnostics",
        "Investigation type",
        present(diag["Test"]).sum(),
        len(diag)
    )

    add(
        "Diagnostics",
        "Request timestamp",
        diag["Requested"].notna().sum(),
        len(diag)
    )

    add(
        "Diagnostics",
        "Receipt / procedure timestamp",
        diag["Specimen Received / Performed"]
        .notna().sum(),
        len(diag)
    )

    add(
        "Diagnostics",
        "Recorded report timestamp",
        diag["Reported"].notna().sum(),
        len(diag)
    )

    add(
        "Diagnostics",
        "Verified report timestamp",
        0,
        len(diag)
    )

    return pd.DataFrame(rows)


quality = completeness_table(
    admissions,
    opd,
    diagnostics
)

quality_completed = quality["Completed"].sum()
quality_expected = quality["Expected"].sum()

overall_completeness = percent(
    quality_completed,
    quality_expected
)

quality_summary = (
    quality.groupby("Domain", as_index=False)
    [["Completed", "Expected"]]
    .sum()
)

quality_summary["Completeness (%)"] = (
    quality_summary["Completed"]
    / quality_summary["Expected"].replace(0, np.nan)
    * 100
)


# ============================================================
# 10. KPI DEFINITIONS
# ============================================================

KPI_DEFINITIONS = [

    {
        "name": "01. General OPD attendance",
        "definition": (
            "Number of patient encounters in the "
            "General OPD during a reporting period."
        ),
        "formula": (
            "Count of unique General OPD encounter IDs."
        ),
        "current": (
            "The case study reports approximately "
            "20–30 patients daily. The handwritten workbook "
            "figure is 20 patients per day."
        ),
        "source": (
            "Department Figures and OPD Visits worksheets; "
            "case study organization background."
        ),
        "frequency": "Daily, weekly and monthly.",
        "relevance": (
            "Supports staffing, clinic scheduling "
            "and resource allocation."
        ),
        "limitation": (
            "The ten prescriptions do not constitute "
            "a complete attendance register."
        ),
        "required": (
            "Unique encounter ID, clinic identifier, "
            "registration date and complete attendance log."
        )
    },

    {
        "name": "02. Inpatient admission volume",
        "definition": (
            "Number of inpatient admission episodes "
            "during the reporting period."
        ),
        "formula": (
            "Count of unique inpatient admission episode IDs."
        ),
        "current": (
            "Count of available numbered discharge-summary "
            "records within the selected period."
        ),
        "source": (
            "Admissions worksheet: admission identifiers "
            "and admission timestamps."
        ),
        "frequency": "Daily and monthly.",
        "relevance": (
            "Supports capacity planning and "
            "monitoring of inpatient demand."
        ),
        "limitation": (
            "The 44 discharge summaries form an incomplete "
            "sample. Some identifiers are partially illegible."
        ),
        "required": (
            "Complete HMIS admission register with "
            "validated unique episode identifiers."
        )
    },

    {
        "name": "03. Admission source distribution",
        "definition": (
            "Distribution of inpatient admissions by "
            "their actual originating service."
        ),
        "formula": (
            "Admissions from each source divided by "
            "all admissions, multiplied by 100."
        ),
        "current": (
            "Actual source distribution is unavailable. Recorded Elective and Emergency "
            "admission types are shown separately, with supporting review flags."
        ),
        "source": (
            "Admissions worksheet: Admission Type and Notes."
        ),
        "frequency": "Monthly.",
        "relevance": (
            "Helps management understand referral pathways "
            "and emergency versus outpatient demand."
        ),
        "limitation": (
            "Admission type and admission source are distinct. "
            "Some elective records mention ER origin; this warrants review, not automatic reclassification. "
            "The medical officer's estimate of ER origin "
            "is not independently verified."
        ),
        "required": (
            "Dedicated admission-source field, standardized "
            "categories and a validated correction process."
        )
    },

    {
        "name": "04. OPD waiting time",
        "definition": (
            "Elapsed time from registration or queue entry "
            "until the consultation begins."
        ),
        "formula": (
            "Consultation-start timestamp minus "
            "registration or queue-entry timestamp."
        ),
        "current": (
            "Not calculable from the available prescriptions."
        ),
        "source": (
            "OPD Visits worksheet contains prescription "
            "timestamps but not the required waiting-time events."
        ),
        "frequency": "Daily and monthly.",
        "relevance": (
            "Supports queue management, patient experience "
            "and OPD staffing decisions."
        ),
        "limitation": (
            "Prescription-print time cannot establish "
            "the start or duration of the patient's wait."
        ),
        "required": (
            "Unique encounter ID, registration timestamp "
            "and consultation-start timestamp."
        )
    },

    {
        "name": "05. OPD-to-admission time",
        "definition": (
            "Elapsed time between the decision to admit "
            "a patient and the patient's arrival at the ward."
        ),
        "formula": (
            "Ward-arrival timestamp minus "
            "admission-decision timestamp."
        ),
        "current": (
            "Indicative difference between recorded OPD "
            "prescription time and matched admission time."
        ),
        "source": (
            "OPD Visits worksheet: OPD Date/Time and "
            "Matched Admission Date/Time."
        ),
        "frequency": "Monthly.",
        "relevance": (
            "Helps identify potential delays in transferring "
            "patients from outpatient care to inpatient care."
        ),
        "limitation": (
            "Only six matched records are available in the "
            "full sample. Neither endpoint is validated "
            "as the intended process event."
        ),
        "required": (
            "Admission request or decision timestamp, "
            "ward-arrival timestamp and linked encounter ID."
        )
    },

    {
        "name": "06. Diagnostic turnaround time",
        "definition": (
            "Elapsed time between an investigation request "
            "and availability of the verified report."
        ),
        "formula": (
            "Verified report timestamp minus "
            "investigation request timestamp."
        ),
        "current": (
            "Recorded request-to-report duration and "
            "intermediate stages for available investigations."
        ),
        "source": (
            "Lab & Radiology TAT worksheet."
        ),
        "frequency": (
            "Monthly, separately for laboratory "
            "and radiology services."
        ),
        "relevance": (
            "Supports investigation workflow analysis "
            "and identification of potential bottlenecks."
        ),
        "limitation": (
            "Three reports relate to one patient. "
            "Recorded report time is not independently "
            "validated as the verification timestamp."
        ),
        "required": (
            "Complete investigation register, request, "
            "receipt or procedure and verified-report timestamps."
        )
    },

    {
        "name": "07. Data completeness rate",
        "definition": (
            "Proportion of expected applicable reporting "
            "fields that contain available information."
        ),
        "formula": (
            "Completed applicable fields divided by "
            "expected applicable fields, multiplied by 100."
        ),
        "current": (
            "A field-weighted assessment across selected "
            "admission, OPD and diagnostic reporting fields."
        ),
        "source": (
            "Admissions, OPD Visits and "
            "Lab & Radiology TAT worksheets."
        ),
        "frequency": "Weekly and monthly.",
        "relevance": (
            "Identifies information gaps that prevent "
            "reliable management reporting."
        ),
        "limitation": (
            "This is a prototype-defined field-availability "
            "assessment, not an official hospital HMIS audit. "
            "A populated field may still be inaccurate."
        ),
        "required": (
            "Hospital-approved mandatory-field definitions, "
            "applicability rules and complete HMIS extracts."
        )
    },

    {
        "name": "08. Admission classification discrepancy rate",
        "definition": (
            "Proportion of audited admission records "
            "whose classifications conflict with "
            "supporting documentation."
        ),
        "formula": (
            "Confirmed discrepancies divided by "
            "all systematically audited records, "
            "multiplied by 100."
        ),
        "current": (
            "Observed elective records mentioning ER origin "
            "divided by all selected admission records. "
            "After-hours elective admissions are flagged separately."
        ),
        "source": (
            "Admissions worksheet: Admission Type, "
            "Notes and Admission Date/Time."
        ),
        "frequency": "Monthly.",
        "relevance": (
            "Supports classification validation "
            "and identification of recording inconsistencies."
        ),
        "limitation": (
            "The potential inconsistency proportion is not a "
            "formal audited discrepancy rate. After-hours "
            "admission alone does not prove misclassification."
        ),
        "required": (
            "Systematic record audit, standardized source "
            "definitions and validated correction logs."
        )
    }
]


def explain_kpi(index):

    item = KPI_DEFINITIONS[index]

    with st.expander(item["name"]):

        st.markdown(
            f"**Operational definition:** {item['definition']}"
        )

        st.markdown(
            f"**Intended calculation:** {item['formula']}"
        )

        st.markdown(
            f"**Current implementation:** {item['current']}"
        )

        st.markdown(
            f"**Data source:** {item['source']}"
        )

        st.markdown(
            f"**Reporting frequency:** {item['frequency']}"
        )

        st.markdown(
            f"**Management relevance:** {item['relevance']}"
        )

        st.markdown(
            f"**Current limitation:** {item['limitation']}"
        )

        st.markdown(
            f"**Required HMIS data:** {item['required']}"
        )


# ============================================================
# 11. DASHBOARD HEADER
# ============================================================

render_html(
    """
    <div class="hospital-header">
        <div class="header-eyebrow">
            GHURKI TRUST TEACHING HOSPITAL
        </div>
        <div class="header-title">
            Department Performance Dashboard
        </div>
        <div class="header-subtitle">
            Gastroenterology Department |
            Executive and Operational Reporting
        </div>
        <div class="header-tag">
            HMIS Reporting Prototype · November 2026
        </div>
    </div>
    """
)

st.caption(
    f"Selected reporting period: "
    f"{start_date.strftime('%d %b %Y')} – "
    f"{end_date.strftime('%d %b %Y')}  |  "
    f"{admission_count} inpatient records · "
    f"{opd_count} OPD prescriptions · "
    f"{diagnostic_count} investigation reports"
)

st.info(
    "This prototype demonstrates the management information "
    "available from existing departmental records. "
    "Sample-based observations, hospital-reported figures "
    "and unavailable indicators are distinguished throughout."
)

executive_tab, operational_tab, quality_tab = st.tabs(
    [
        "Executive View",
        "Operational View",
        "Data Quality & Reporting"
    ]
)


# ============================================================
# 12. EXECUTIVE VIEW
# ============================================================

with executive_tab:

    section(
        "Executive performance overview",
        "Core management indicators and their "
        "current reporting limitations."
    )

    c1, c2, c3, c4 = st.columns(4)

    with c1:
        metric_card(
            "General OPD attendance",
            "20–30/day",
            "Case study estimate; handwritten figure: "
            f"{fmt(reported_opd, 0)} patients/day.",
            "Hospital-reported"
        )

    with c2:
        metric_card(
            "Inpatient admission volume",
            str(admission_count),
            "Available admission episodes, "
            "not total departmental admissions."
        )

    with c3:
        metric_card(
            "Recorded emergency classification",
            fmt(emergency_pct, 1, "%"),
            f"{emergency_count} of {admission_count} "
            "sampled records; true source unavailable.",
            "Review required"
        )

    with c4:
        metric_card(
            "OPD waiting time",
            "N/A",
            "Registration and consultation-start "
            "timestamps unavailable.",
            "Unavailable"
        )

    c5, c6, c7, c8 = st.columns(4)

    with c5:
        metric_card(
            "OPD-to-admission duration",
            fmt(proxy_mean, 2, " hrs"),
            f"Mean proxy duration from "
            f"{matched_count} matched records.",
            "Indicative only"
        )

    with c6:
        metric_card(
            "Diagnostic turnaround",
            "N/A",
            f"{diagnostic_count} reports from "
            f"{diagnostic_patients} patient(s); "
            "department-wide KPI unavailable.",
            "Limited evidence"
        )

    with c7:
        metric_card(
            "Sample field completeness",
            fmt(overall_completeness, 1, "%"),
            f"{quality_completed} of {quality_expected} "
            "prototype-defined field opportunities."
        )

    with c8:
        metric_card(
            "Potential classification inconsistencies",
            fmt(conflict_pct, 1, "%"),
            f"{conflict_count} documented review flags; "
            "not a formal audit rate.",
            "Review required"
        )

    # --------------------------------------------------------
    # Admission classification
    # --------------------------------------------------------

    section(
        "Admission classification and reliability",
        "Recorded categories are available, but actual "
        "admission pathways require validation."
    )

    left, right = st.columns([1.1, 1])

    with left:

        if admission_count > 0:

            classification = (
                admissions["Recorded Type"]
                .value_counts()
                .rename_axis("Recorded type")
                .reset_index(name="Records")
            )

            fig = px.pie(
                classification,
                names="Recorded type",
                values="Records",
                hole=0.72,
                title="Recorded admission classification",
                color="Recorded type",
                color_discrete_map={
                    "Elective": TEAL,
                    "Emergency": AMBER,
                    "Not Recorded": MUTED
                }
            )

            fig.update_traces(
                textposition="outside",
                textinfo="percent",
                hovertemplate=(
                    "%{label}<br>"
                    "Records: %{value}<br>"
                    "Share: %{percent}"
                    "<extra></extra>"
                )
            )

            fig.add_annotation(
                text=f"<b>{admission_count}</b><br>Records",
                x=0.5,
                y=0.5,
                font=dict(size=20, color=NAVY),
                showarrow=False
            )

            show_chart(fig, 360)

        else:
            empty_chart()

    with right:

        insight(
            "Recorded classifications",
            f"{elective_count} admissions are recorded "
            f"as elective and {emergency_count} as emergency."
        )

        insight(
            "Medical officer's estimate",
            "The case study reports an estimated 60–70% "
            "of admissions originating through the ER. "
            "This is an unverified interview estimate, "
            "not a measured admission-source distribution.",
            AMBER
        )

        insight(
            "Records requiring review",
            f"{conflict_count} elective records explicitly "
            f"mention ER origin. {after_hours_count} elective "
            "admissions occurred between 19:00 and 08:00. "
            "The two categories may overlap.",
            AMBER
        )

    st.caption(
        "Admission type is not necessarily equivalent "
        "to admission source. The discrepancy between "
        "recorded classifications and interview estimates "
        "cannot establish the true emergency-origin rate."
    )

    # --------------------------------------------------------
    # Supplementary KPIs
    # --------------------------------------------------------

    section(
        "Supplementary departmental indicators",
        "Capacity, activity and inpatient outcomes "
        "from the available evidence."
    )

    c1, c2, c3, c4 = st.columns(4)

    with c1:
        metric_card(
            "Reported average bed occupancy",
            fmt(reported_occupancy, 0, "%"),
            f"{fmt(reported_census, 0)} patients "
            f"across {fmt(beds, 0)} beds on average.",
            "Hospital-reported"
        )

    with c2:
        metric_card(
            "Average length of stay",
            fmt(average_los, 2, " days"),
            f"Calculated from {len(los_values)} "
            "valid sampled stays."
        )

    with c3:
        metric_card(
            "Discharged as improved",
            fmt(improved_pct, 1, "%"),
            f"{improved_count} of "
            f"{len(known_outcomes)} recorded outcomes."
        )

    with c4:
        metric_card(
            "Weekly endoscopies",
            fmt(endoscopies, 0),
            "Reported procedure activity.",
            "Hospital-reported"
        )

    left, right = st.columns(2)

    with left:

        if pd.notna(beds) and beds > 0:

            fig = go.Figure()

            fig.add_trace(
                go.Bar(
                    y=["Reported ward capacity"],
                    x=[reported_census],
                    orientation="h",
                    name="Average occupied",
                    marker_color=TEAL,
                    text=[fmt(reported_census, 0)],
                    textposition="inside"
                )
            )

            fig.add_trace(
                go.Bar(
                    y=["Reported ward capacity"],
                    x=[vacant_beds],
                    orientation="h",
                    name="Average vacant",
                    marker_color="#DCE5EC",
                    text=[fmt(vacant_beds, 0)],
                    textposition="inside"
                )
            )

            fig.update_layout(
                barmode="stack",
                title="Reported ward capacity utilization",
                xaxis_title="Beds",
                yaxis_title=None
            )

            fig.update_xaxes(
                range=[0, beds]
            )

            show_chart(fig, 250)

        else:
            empty_chart("Reported capacity is unavailable.")

        st.caption(
            "Derived from handwritten departmental averages. "
            "The underlying measurement period is unspecified."
        )

    with right:

        if admission_count > 0:

            monthly = (
                admissions.groupby("Month")
                .size()
                .reset_index(name="Sampled admissions")
            )

            fig = px.bar(
                monthly,
                x="Month",
                y="Sampled admissions",
                title="Monthly sampled inpatient activity",
                text="Sampled admissions",
                color_discrete_sequence=[TEAL]
            )

            fig.update_traces(
                textposition="outside"
            )

            fig.update_layout(
                xaxis_title=None,
                yaxis_title="Sampled records"
            )

            show_chart(fig, 250)

        else:
            empty_chart()

        st.caption(
            "Changes in sample counts may reflect document "
            "availability rather than changes in actual demand."
        )

    # --------------------------------------------------------
    # Management implications
    # --------------------------------------------------------

    section(
        "Management considerations",
        "What the available evidence can and cannot "
        "support at the executive level."
    )

    insight(
        "Visibility",
        "Consolidating the available records allows management "
        "to inspect sampled activity, recorded classifications, "
        "patient durations and reported capacity in one place."
    )

    insight(
        "Reliability",
        "A consolidated dashboard does not resolve missing "
        "timestamps, incomplete admission coverage or "
        "inconsistent source classifications.",
        AMBER
    )

    insight(
        "Operational integration",
        "A production dashboard would require validated "
        "information drawn directly from the existing HMIS, "
        "rather than a parallel reporting system."
    )

    section(
        "Core KPI definitions",
        "Expand each indicator to inspect its calculation, "
        "management relevance and reporting requirements."
    )

    for index in range(len(KPI_DEFINITIONS)):
        explain_kpi(index)


# ============================================================
# 13. OPERATIONAL VIEW
# ============================================================

with operational_tab:

    section(
        "General OPD activity",
        "Reported outpatient activity and the available "
        "prescription sample."
    )

    c1, c2, c3, c4 = st.columns(4)

    with c1:
        metric_card(
            "Reported daily OPD attendance",
            fmt(reported_opd, 0),
            "Handwritten departmental figure. "
            "Case study range: 20–30.",
            "Hospital-reported"
        )

    with c2:
        metric_card(
            "General OPD operating days",
            fmt(opd_days, 0, "/week"),
            "Reported weekly operating schedule.",
            "Hospital-reported"
        )

    with c3:
        metric_card(
            "Estimated weekly attendance",
            fmt(estimated_weekly_opd, 0),
            "Reported daily average multiplied "
            "by operating days.",
            "Indicative only"
        )

    with c4:
        metric_card(
            "Available OPD prescriptions",
            str(opd_count),
            "Documentary sample within "
            "the selected period."
        )

    if opd_count > 0:

        daily_opd = (
            opd.groupby("OPD Date")
            .size()
            .reset_index(name="Prescription records")
        )

        fig = px.bar(
            daily_opd,
            x="OPD Date",
            y="Prescription records",
            title="Available OPD prescriptions by date",
            text="Prescription records",
            color_discrete_sequence=[TEAL]
        )

        fig.update_traces(
            textposition="outside"
        )

        fig.update_layout(
            xaxis_title="Prescription date",
            yaxis_title="Available records"
        )

        show_chart(fig, 310)

    else:
        empty_chart()

    st.caption(
        "The chart describes available prescriptions only. "
        "Dates without documents cannot be interpreted "
        "as days with no OPD attendance."
    )

    # --------------------------------------------------------
    # OPD waiting time
    # --------------------------------------------------------

    section(
        "OPD waiting time",
        "Intended measurement of the outpatient queue."
    )

    c1, c2 = st.columns([1, 2])

    with c1:
        metric_card(
            "Actual OPD waiting time",
            "N/A",
            "Both required process timestamps "
            "are unavailable.",
            "Unavailable"
        )

    with c2:

        st.markdown(
            """
            **Intended patient journey**

            Registration / queue entry → Consultation start
            → Prescription

            **Available information:** Prescription-print time.

            **Missing information:** Registration or queue-entry
            time and consultation-start time.
            """
        )

    st.warning(
        "Actual waiting time cannot be inferred from "
        "prescription-print timestamps."
    )

    explain_kpi(3)

    # --------------------------------------------------------
    # Inpatient activity
    # --------------------------------------------------------

    section(
        "Inpatient admission activity",
        "Temporal patterns within the available "
        "discharge-summary sample."
    )

    c1, c2 = st.columns(2)

    with c1:

        if admission_count > 0:

            daily = (
                admissions.groupby("Admission Date")
                .size()
                .reset_index(name="Records")
            )

            fig = px.bar(
                daily,
                x="Admission Date",
                y="Records",
                title="Sampled admissions by date",
                color_discrete_sequence=[TEAL]
            )

            fig.update_layout(
                xaxis_title="Admission date",
                yaxis_title="Sampled records"
            )

            show_chart(fig, 330)

        else:
            empty_chart()

    with c2:

        if admission_count > 0:

            weekday_order = [
                "Monday",
                "Tuesday",
                "Wednesday",
                "Thursday",
                "Friday",
                "Saturday",
                "Sunday"
            ]

            weekdays = (
                admissions["Weekday"]
                .value_counts()
                .reindex(weekday_order, fill_value=0)
                .rename_axis("Weekday")
                .reset_index(name="Records")
            )

            fig = px.bar(
                weekdays,
                x="Weekday",
                y="Records",
                title="Sampled admissions by weekday",
                text="Records",
                color_discrete_sequence=[NAVY]
            )

            fig.update_layout(
                xaxis_title=None,
                yaxis_title="Sampled records"
            )

            show_chart(fig, 330)

        else:
            empty_chart()

    # --------------------------------------------------------
    # Admission timing
    # --------------------------------------------------------

    section(
        "Admission timing and classification",
        "The shaded hours represent the after-hours "
        "review window specified in the case study."
    )

    if admission_count > 0:

        hourly = (
            admissions.groupby(
                ["Admission Hour", "Recorded Type"]
            )
            .size()
            .reset_index(name="Records")
        )

        fig = px.bar(
            hourly,
            x="Admission Hour",
            y="Records",
            color="Recorded Type",
            barmode="stack",
            title="Recorded admission types by hour",
            color_discrete_map={
                "Elective": TEAL,
                "Emergency": AMBER,
                "Not Recorded": MUTED
            }
        )

        fig.add_vrect(
            x0=-0.5,
            x1=7.5,
            fillcolor=AMBER,
            opacity=0.10,
            line_width=0,
            layer="below"
        )

        fig.add_vrect(
            x0=18.5,
            x1=23.5,
            fillcolor=AMBER,
            opacity=0.10,
            line_width=0,
            layer="below"
        )

        fig.update_xaxes(
            tickmode="linear",
            tick0=0,
            dtick=1,
            range=[-0.5, 23.5],
            title="Admission hour (24-hour clock)"
        )

        fig.update_yaxes(
            title="Sampled records",
            rangemode="tozero"
        )

        show_chart(fig, 370)

    else:
        empty_chart()

    c1, c2, c3 = st.columns(3)

    with c1:
        metric_card(
            "Potential classification inconsistencies",
            str(conflict_count),
            "Elective records explicitly mentioning ER.",
            "Review required"
        )

    with c2:
        metric_card(
            "After-hours elective admissions",
            str(after_hours_count),
            f"19:00–08:00; {fmt(after_hours_pct, 2, chr(37))} of all admissions; "
            f"{fmt(after_hours_elective_pct, 2, chr(37))} of elective admissions.",
            "Review required"
        )

    with c3:
        metric_card(
            "Distinct records flagged",
            str(review_count),
            "Combined review flags with "
            "overlapping records counted once.",
            "Review required"
        )

    st.caption(
        "After-hours admission is a screening criterion, "
        "not proof of an incorrect admission classification."
    )

    explain_kpi(2)

    # --------------------------------------------------------
    # OPD-to-admission
    # --------------------------------------------------------

    section(
        "OPD-to-admission duration",
        "Indicative durations calculated from matched "
        "prescription and admission timestamps."
    )

    c1, c2, c3, c4 = st.columns(4)

    with c1:
        metric_card(
            "Mean proxy duration",
            fmt(proxy_mean, 2, " hrs"),
            f"{matched_count} matched records.",
            "Indicative only"
        )

    with c2:
        metric_card(
            "Median proxy duration",
            fmt(proxy_median, 2, " hrs"),
            "Middle observed duration.",
            "Indicative only"
        )

    with c3:
        metric_card(
            "Shortest observed duration",
            fmt(proxy_min * 60, 1, " min"),
            "Minimum matched duration.",
            "Indicative only"
        )

    with c4:
        metric_card(
            "Longest observed duration",
            fmt(proxy_max, 2, " hrs"),
            "Maximum matched duration.",
            "Indicative only"
        )

    if matched_count > 0:

        proxy_plot = matched_opd[
            ["Record", "Proxy Hours"]
        ].sort_values("Proxy Hours")

        fig = px.bar(
            proxy_plot,
            x="Proxy Hours",
            y="Record",
            orientation="h",
            title="Individual matched OPD-to-admission durations",
            color_discrete_sequence=[TEAL],
            text_auto=".2f"
        )

        fig.add_vline(
            x=proxy_median,
            line_dash="dash",
            line_color=AMBER,
            annotation_text="Sample median",
            annotation_position="top right"
        )

        fig.update_layout(
            xaxis_title="Indicative duration (hours)",
            yaxis_title="Document record"
        )

        show_chart(fig, 340)

        proxy_table = matched_opd[
            ["Record", "Proxy Hours"]
        ].copy()

        proxy_table["Duration (minutes)"] = (
            proxy_table["Proxy Hours"] * 60
        ).round(1)

        proxy_table["Proxy Hours"] = (
            proxy_table["Proxy Hours"].round(2)
        )

        proxy_table = proxy_table.rename(
            columns={
                "Proxy Hours": "Duration (hours)"
            }
        )

        with st.expander("View matched-duration records"):

            st.dataframe(
                proxy_table,
                use_container_width=True,
                hide_index=True
            )

    else:
        empty_chart("No matched OPD records in this period.")

    st.warning(
        "These descriptive statistics do not establish "
        "a reliable departmental average. The recorded "
        "prescription and admission timestamps are not "
        "validated decision-to-ward-arrival events."
    )

    explain_kpi(4)

    # --------------------------------------------------------
    # Diagnostic turnaround
    # --------------------------------------------------------

    section(
        "Laboratory and radiology turnaround",
        "Individual investigation durations and "
        "the stages of the recorded diagnostic process."
    )

    c1, c2, c3 = st.columns(3)

    with c1:
        metric_card(
            "Available investigation reports",
            str(diagnostic_count),
            f"Reports from {diagnostic_patients} patient(s).",
            "Limited evidence"
        )

    with c2:
        metric_card(
            "Laboratory observed mean",
            fmt(laboratory["Total Hours"].mean(), 2, " hrs"),
            f"{len(laboratory)} available laboratory tests.",
            "Limited evidence"
        )

    with c3:
        metric_card(
            "Radiology observed mean",
            fmt(radiology["Total Hours"].mean(), 2, " hrs"),
            f"{len(radiology)} available radiology tests.",
            "Limited evidence"
        )

    if diagnostic_count > 0:

        diagnostic_plot = diagnostics.dropna(
            subset=[
                "Request to Procedure",
                "Procedure to Report"
            ]
        ).copy()

        if not diagnostic_plot.empty:

            fig = go.Figure()

            fig.add_trace(
                go.Bar(
                    y=diagnostic_plot["Test"],
                    x=diagnostic_plot["Request to Procedure"],
                    name="Request to receipt / procedure",
                    orientation="h",
                    marker_color=NAVY,
                    hovertemplate=(
                        "%{y}<br>"
                        "Stage duration: %{x:.2f} hours"
                        "<extra></extra>"
                    )
                )
            )

            fig.add_trace(
                go.Bar(
                    y=diagnostic_plot["Test"],
                    x=diagnostic_plot["Procedure to Report"],
                    name="Receipt / procedure to report",
                    orientation="h",
                    marker_color=TEAL,
                    hovertemplate=(
                        "%{y}<br>"
                        "Stage duration: %{x:.2f} hours"
                        "<extra></extra>"
                    )
                )
            )

            fig.update_layout(
                barmode="stack",
                title="Recorded diagnostic turnaround by stage",
                xaxis_title="Elapsed hours",
                yaxis_title=None
            )

            show_chart(fig, 340)

        diagnostic_table = diagnostics[
            [
                "Test",
                "Service",
                "Request to Procedure",
                "Procedure to Report",
                "Total Hours"
            ]
        ].copy()

        numeric_columns = [
            "Request to Procedure",
            "Procedure to Report",
            "Total Hours"
        ]

        diagnostic_table[numeric_columns] = (
            diagnostic_table[numeric_columns].round(2)
        )

        diagnostic_table = diagnostic_table.rename(
            columns={
                "Request to Procedure": "Request to procedure (hrs)",
                "Procedure to Report": "Procedure to report (hrs)",
                "Total Hours": "Total turnaround (hrs)"
            }
        )

        st.dataframe(
            diagnostic_table,
            use_container_width=True,
            hide_index=True
        )

    else:
        empty_chart()

    insight(
        "Diagnostic evidence limitation",
        "The full dataset contains three investigations "
        "from one patient. These observations illustrate "
        "the diagnostic process but cannot establish "
        "department-wide laboratory or radiology performance.",
        AMBER
    )

    explain_kpi(5)

    # --------------------------------------------------------
    # Length of stay
    # --------------------------------------------------------

    section(
        "Inpatient length of stay",
        "Supplementary operational analysis using "
        "available admission and discharge timestamps."
    )

    c1, c2, c3 = st.columns(3)

    with c1:
        metric_card(
            "Mean length of stay",
            fmt(average_los, 2, " days"),
            f"{len(los_values)} valid sampled durations."
        )

    with c2:
        metric_card(
            "Median length of stay",
            fmt(median_los, 2, " days"),
            "Less sensitive to unusually long stays."
        )

    with c3:
        metric_card(
            "Usable stay durations",
            str(len(los_values)),
            "Non-negative admission-to-discharge intervals."
        )

    left, right = st.columns(2)

    with left:

        if not los_values.empty:

            fig = px.histogram(
                admissions.dropna(subset=["LOS Days"]),
                x="LOS Days",
                nbins=12,
                title="Distribution of sampled length of stay",
                color_discrete_sequence=[TEAL]
            )

            fig.update_layout(
                xaxis_title="Length of stay (days)",
                yaxis_title="Sampled admissions",
                bargap=0.08
            )

            show_chart(fig, 340)

        else:
            empty_chart()

    with right:

        if not los_values.empty:

            diagnosis_los = (
                admissions.dropna(subset=["LOS Days"])
                .groupby("Diagnosis Group", as_index=False)
                .agg(
                    Average_LOS=("LOS Days", "mean"),
                    Records=("LOS Days", "count")
                )
                .sort_values("Average_LOS")
            )

            fig = px.bar(
                diagnosis_los,
                x="Average_LOS",
                y="Diagnosis Group",
                orientation="h",
                title="Mean length of stay by diagnosis category",
                hover_data=["Records"],
                text_auto=".2f",
                color_discrete_sequence=[NAVY]
            )

            fig.update_layout(
                xaxis_title="Mean length of stay (days)",
                yaxis_title=None
            )

            show_chart(
                fig,
                max(340, len(diagnosis_los) * 32 + 100)
            )

        else:
            empty_chart()

    st.caption(
        "Diagnosis-specific averages are descriptive. "
        "Small groups and incomplete coverage limit "
        "comparisons between clinical categories."
    )

    # --------------------------------------------------------
    # Reconstructed ward census
    # --------------------------------------------------------

    section(
        "Reconstructed ward census",
        "A supplementary estimate of sampled patients "
        "present at midnight."
    )

    census_records = admissions.loc[
        admissions["Admission Date/Time"].notna()
        & admissions["Discharge Date/Time"].notna()
        & admissions["LOS Days"].notna()
    ].copy()

    if not census_records.empty:

        census_dates = pd.date_range(
            start=pd.Timestamp(start_date),
            end=pd.Timestamp(end_date),
            freq="D"
        )

        census_values = []

        for midnight in census_dates:

            count = (
                (
                    census_records["Admission Date/Time"]
                    <= midnight
                )
                & (
                    census_records["Discharge Date/Time"]
                    > midnight
                )
            ).sum()

            census_values.append({
                "Date": midnight,
                "Sampled patients present": int(count)
            })

        census_df = pd.DataFrame(census_values)

        fig = px.area(
            census_df,
            x="Date",
            y="Sampled patients present",
            title="Reconstructed midnight census — sample only",
            color_discrete_sequence=[TEAL]
        )

        fig.update_traces(
            line_shape="hv",
            line=dict(width=2)
        )

        fig.update_layout(
            xaxis_title="Date",
            yaxis_title="Sampled patients present"
        )

        show_chart(fig, 320)

        st.caption(
            "This reconstruction counts selected sampled stays "
            "that overlap midnight. It excludes unavailable "
            "records and stays admitted before the selected "
            "admission period. It is not the actual ward census "
            "or a validated bed-occupancy series."
        )

    else:
        empty_chart("No usable inpatient stays for reconstruction.")

    # --------------------------------------------------------
    # Discharge outcomes
    # --------------------------------------------------------

    section(
        "Recorded discharge outcomes",
        "Descriptive outcomes from available discharge summaries."
    )

    if admission_count > 0:

        outcomes = (
            admissions["Outcome"]
            .value_counts()
            .rename_axis("Outcome")
            .reset_index(name="Records")
        )

        fig = px.bar(
            outcomes,
            x="Outcome",
            y="Records",
            text="Records",
            title="Recorded discharge outcomes",
            color_discrete_sequence=[TEAL]
        )

        fig.update_traces(
            textposition="outside"
        )

        fig.update_layout(
            xaxis_title=None,
            yaxis_title="Sampled records"
        )

        show_chart(fig, 290)

    else:
        empty_chart()

    st.caption(
        "Recorded improvement is not a risk-adjusted "
        "clinical quality or treatment-effectiveness measure."
    )


# ============================================================
# 14. DATA QUALITY & REPORTING
# ============================================================

with quality_tab:

    section(
        "Data reliability and reporting readiness",
        "Assessing the information available to management "
        "and the gaps that prevent reliable KPI reporting."
    )

    c1, c2, c3, c4 = st.columns(4)

    with c1:
        metric_card(
            "Inpatient documents",
            str(admission_count),
            f"Full documentary sample: {len(admissions_all)}."
        )

    with c2:
        metric_card(
            "OPD prescriptions",
            str(opd_count),
            f"Full documentary sample: {len(opd_all)}."
        )

    with c3:
        metric_card(
            "Investigation reports",
            str(diagnostic_count),
            f"Full documentary sample: "
            f"{len(diagnostics_all)}."
        )

    with c4:
        metric_card(
            "Sample field completeness",
            fmt(overall_completeness, 1, "%"),
            f"{quality_completed} of {quality_expected} applicable fields."
        )

    # --------------------------------------------------------
    # Documentary evidence
    # --------------------------------------------------------

    section(
        "Available documentary evidence",
        "Corresponds to Exhibit 1 of the teaching case."
    )

    evidence = pd.DataFrame(
        [
            {
                "Source": "Inpatient discharge summaries",
                "Full sample": len(admissions_all),
                "Selected records": admission_count,
                "Primary limitation": "Incomplete admission register"
            },
            {
                "Source": "OPD prescriptions",
                "Full sample": len(opd_all),
                "Selected records": opd_count,
                "Primary limitation": "Missing queue and consultation timestamps"
            },
            {
                "Source": "Laboratory and radiology reports",
                "Full sample": len(diagnostics_all),
                "Selected records": diagnostic_count,
                "Primary limitation": "All reports relate to one patient"
            },
            {
                "Source": "Handwritten departmental figures",
                "Full sample": 1,
                "Selected records": 1,
                "Primary limitation": "Unspecified measurement period"
            }
        ]
    )

    with st.expander("View documentary evidence"):
        st.dataframe(
            evidence,
            use_container_width=True,
            hide_index=True
        )

    # --------------------------------------------------------
    # Completeness
    # --------------------------------------------------------

    section(
        "Data completeness assessment",
        "Availability of selected fields required "
        "for the proposed management indicators."
    )

    domain_columns = st.columns(3)

    for column, domain in zip(
        domain_columns,
        ["Admissions", "OPD", "Diagnostics"]
    ):

        row = quality_summary.loc[
            quality_summary["Domain"].eq(domain)
        ].iloc[0]

        with column:

            metric_card(
                f"{domain} field completeness",
                fmt(row["Completeness (%)"], 1, "%"),
                f"{int(row['Completed'])} of "
                f"{int(row['Expected'])} applicable fields."
            )

    chart_quality = quality.loc[
        quality["Expected"] > 0
    ].copy()

    if not chart_quality.empty:

        chart_quality["Field"] = (
            chart_quality["Domain"]
            + " | "
            + chart_quality["Required field"]
        )

        chart_quality = chart_quality.sort_values("Completeness (%)")
        available = chart_quality["Completeness (%)"]
        fig = go.Figure()
        for name, values, color in [
            ("Available", available, TEAL),
            ("Unavailable", 100 - available, "#C98282")
        ]:
            fig.add_trace(go.Bar(
                name=name, x=values, y=chart_quality["Field"],
                orientation="h", marker_color=color,
                text=[f"{v:.0f}%" if v >= 8 else "" for v in values],
                textposition="inside", textfont=dict(color="white"),
                customdata=chart_quality[["Completed", "Expected"]],
                hovertemplate="%{y}<br>%{fullData.name}: %{x:.1f}%<br>Completed: %{customdata[0]} / %{customdata[1]}<extra></extra>"
            ))
        fig.update_layout(barmode="stack", title="Reporting-field availability")
        fig.update_xaxes(range=[0, 100], title="Field availability (%)", ticksuffix="%")
        fig.update_yaxes(title=None)
        show_chart(fig, max(500, len(chart_quality) * 32 + 120))

    else:
        empty_chart()

    quality_display = quality.copy()

    quality_display["Completeness (%)"] = (
        quality_display["Completeness (%)"].round(2)
    )

    with st.expander("View detailed field completeness"):
        st.dataframe(
            quality_display,
            use_container_width=True,
            hide_index=True
        )

    with st.expander(
        "Completeness calculation and methodology",
        expanded=False
    ):

        st.markdown(
            """
            **Formula**

            Completed applicable fields ÷ expected applicable
            fields × 100.

            **Scope**

            The assessment covers selected fields required
            for the proposed management indicators across
            admissions, OPD and diagnostics.

            **Weighting**

            Each applicable record-field opportunity receives
            equal weight. The aggregate rate is therefore
            weighted by record and field counts rather than
            an equal average of the three departmental rates.

            **Applicability**

            Admission-decision and ward-arrival timestamps
            are assessed only for prescriptions whose recorded
            disposition indicates admission.

            **Missing versus unavailable**

            A field absent from the supplied workbook is treated
            as unavailable to the prototype. This does not prove
            that the corresponding information is absent from
            the hospital's complete HMIS.

            **Accuracy**

            Field availability is not the same as correctness.
            A populated admission classification can still
            require validation.

            **Status**

            The selected fields and denominator are defined
            for this academic prototype and have not been
            approved as a hospital-wide audit standard.
            """
        )

    # --------------------------------------------------------
    # Match coverage
    # --------------------------------------------------------

    section(
        "OPD record linkage",
        "Availability of matched prescription and admission times."
    )

    match_table = pd.DataFrame(
        {
            "Linkage status": [
                "Matched duration available",
                "No usable matched duration"
            ],
            "Records": [
                matched_count,
                opd_count - matched_count
            ]
        }
    )

    left, right = st.columns([1, 1])

    with left:

        if opd_count > 0:

            fig = px.pie(
                match_table,
                names="Linkage status",
                values="Records",
                hole=0.7,
                title="Available OPD record linkage",
                color="Linkage status",
                color_discrete_map={
                    "Matched duration available": TEAL,
                    "No usable matched duration": MUTED
                }
            )

            fig.update_traces(
                textinfo="percent+value"
            )

            show_chart(fig, 300)

        else:
            empty_chart()

    with right:

        insight(
            "Matched record availability",
            f"{matched_count} of {opd_count} available "
            "prescriptions have a usable matched "
            "admission duration."
        )

        insight(
            "Interpretation",
            "An unmatched prescription is not automatically "
            "a missing admission event. Linkage coverage is "
            "reported separately from mandatory-field "
            "completeness.",
            AMBER
        )

    # --------------------------------------------------------
    # Classification audit
    # --------------------------------------------------------

    section(
        "Admission classification review",
        "Potential inconsistencies and screening flags "
        "from the available inpatient documents."
    )

    c1, c2, c3 = st.columns(3)

    with c1:
        metric_card(
            "Potential classification inconsistencies",
            fmt(conflict_pct, 2, "%"),
            f"{conflict_count} of {admission_count} "
            "selected admission records.",
            "Review required"
        )

    with c2:
        metric_card(
            "After-hours elective / all admissions",
            fmt(after_hours_pct, 2, "%"),
            f"{after_hours_count} of {admission_count} "
            "selected admission records. "
            f"Among elective admissions: {fmt(after_hours_elective_pct, 2, chr(37))} ({after_hours_count}/{elective_count}).",
            "Review required"
        )

    with c3:
        metric_card(
            "Formal discrepancy rate",
            "N/A",
            "Requires systematic validation "
            "of audited records.",
            "Unavailable"
        )

    flagged = admissions.loc[
        admissions["Any Review Flag"]
    ].copy()

    if not flagged.empty:

        flagged["Review reason"] = np.select(
            [
                flagged["Documented Conflict"]
                & flagged["After-hours Elective"],

                flagged["Documented Conflict"],

                flagged["After-hours Elective"]
            ],
            [
                "ER-origin note and after-hours admission",
                "ER-origin note alongside elective classification",
                "After-hours elective admission"
            ],
            default="Review required"
        )

        flagged["Admission date"] = (
            flagged["Admission Date/Time"]
            .dt.strftime("%d %b %Y")
        )

        flagged["Admission time"] = (
            flagged["Admission Date/Time"]
            .dt.strftime("%H:%M")
        )

        audit_table = flagged[
            [
                "Record",
                "Admission date",
                "Admission time",
                "Recorded Type",
                "Review reason"
            ]
        ].copy()

        with st.expander("View flagged admission records"):
            st.dataframe(
                audit_table,
                use_container_width=True,
                hide_index=True
            )

    else:
        st.info(
            "No classification review flags "
            "in the selected admission records."
        )

    st.caption(
        "Review reasons are standardized summaries rather "
        "than original clinical notes. Potential inconsistencies "
        "and after-hours flags are not confirmed errors."
    )

    explain_kpi(7)

    # --------------------------------------------------------
    # KPI readiness matrix
    # --------------------------------------------------------

    section(
        "KPI reporting readiness",
        "Current reporting capability and the information "
        "required for operational HMIS integration."
    )

    readiness = pd.DataFrame(
        [
            {
                "Indicator": "General OPD attendance",
                "Current status": "Reported estimate",
                "Available evidence": "Reported daily average and prescriptions",
                "Required improvement": "Complete encounter register",
                "Frequency": "Daily / weekly / monthly"
            },
            {
                "Indicator": "Inpatient admission volume",
                "Current status": "Sample only",
                "Available evidence": "Available discharge summaries",
                "Required improvement": "Complete admission register",
                "Frequency": "Daily / monthly"
            },
            {
                "Indicator": "Admission source distribution",
                "Current status": "Unavailable",
                "Available evidence": "Recorded admission type only; not actual source",
                "Required improvement": "Validated admission-source field",
                "Frequency": "Monthly"
            },
            {
                "Indicator": "OPD waiting time",
                "Current status": "Unavailable",
                "Available evidence": "Prescription-print timestamps",
                "Required improvement": "Queue-entry and consultation timestamps",
                "Frequency": "Daily / monthly"
            },
            {
                "Indicator": "OPD-to-admission time",
                "Current status": "Indicative only",
                "Available evidence": "Matched prescription and admission times",
                "Required improvement": "Decision and ward-arrival timestamps",
                "Frequency": "Monthly"
            },
            {
                "Indicator": "Diagnostic turnaround",
                "Current status": "Individual observations only",
                "Available evidence": "Three reports from one patient",
                "Required improvement": "Complete verified investigation register",
                "Frequency": "Monthly"
            },
            {
                "Indicator": "Data completeness",
                "Current status": "Prototype assessment",
                "Available evidence": "Selected field availability",
                "Required improvement": "Approved mandatory-field standards",
                "Frequency": "Weekly / monthly"
            },
            {
                "Indicator": "Classification discrepancy rate",
                "Current status": "Observed flags only",
                "Available evidence": "Notes and after-hours screening",
                "Required improvement": "Systematic classification audit",
                "Frequency": "Monthly"
            },
            {
                "Indicator": "Length of stay",
                "Current status": "Sample-based",
                "Available evidence": "Admission and discharge timestamps",
                "Required improvement": "Complete inpatient coverage",
                "Frequency": "Monthly"
            },
            {
                "Indicator": "Daily ward census",
                "Current status": "Partially reconstructable",
                "Available evidence": "Sampled stays and reported census",
                "Required improvement": "Daily census and bed-allocation log",
                "Frequency": "Daily"
            }
        ]
    )

    def readiness_style(value):
        if value == "Unavailable":
            return "background-color: #FBECEC; color: #A43F3D"
        if value in {"Sample only", "Sample-based", "Prototype assessment"}:
            return "background-color: #E8F4F3; color: #087F83"
        if value == "Reported estimate":
            return "background-color: #EAF1F6; color: #426B85"
        return "background-color: #FAF2DF; color: #926A22"

    st.dataframe(
        readiness.style.apply(lambda col: col.map(readiness_style), subset=["Current status"]),
        use_container_width=True,
        hide_index=True,
        height=420
    )

    # --------------------------------------------------------
    # Data collection responsibilities
    # --------------------------------------------------------

    section(
        "Proposed information collection improvements",
        "Illustrative responsibilities for improving "
        "the reliability of future reporting."
    )

    responsibilities = pd.DataFrame(
        [
            {
                "Process": "OPD registration",
                "Required information": "Encounter ID and queue-entry time",
                "Suggested responsibility": "Central registration",
                "Collection point": "Patient registration"
            },
            {
                "Process": "OPD consultation",
                "Required information": "Consultation-start time",
                "Suggested responsibility": "OPD clinical team",
                "Collection point": "Start of consultation"
            },
            {
                "Process": "Admission decision",
                "Required information": "Decision / request timestamp",
                "Suggested responsibility": "Admitting medical officer",
                "Collection point": "Admission request"
            },
            {
                "Process": "Ward admission",
                "Required information": "Ward-arrival time and bed identifier",
                "Suggested responsibility": "Ward nursing team",
                "Collection point": "Patient arrival"
            },
            {
                "Process": "Admission classification",
                "Required information": "Validated source and admission type",
                "Suggested responsibility": "Registration and admitting team",
                "Collection point": "Admission and subsequent review"
            },
            {
                "Process": "Diagnostic investigations",
                "Required information": "Request, procedure and verified report times",
                "Suggested responsibility": "Laboratory and radiology teams",
                "Collection point": "Each investigation stage"
            },
            {
                "Process": "Data quality monitoring",
                "Required information": "Missing fields and correction logs",
                "Suggested responsibility": "MIS and departmental management",
                "Collection point": "Scheduled reporting review"
            }
        ]
    )

    with st.expander("View proposed collection responsibilities"):
        st.dataframe(
            responsibilities,
            use_container_width=True,
            hide_index=True
        )

    st.caption(
        "Responsibilities are proposed for teaching purposes, "
        "not confirmed hospital assignments. Implementation "
        "would require coordination across departments and "
        "consideration of existing staff workloads."
    )

    # --------------------------------------------------------
    # Strategic context
    # --------------------------------------------------------

    section(
        "Strategic context",
        "Building visibility or building reliability?"
    )

    left, right = st.columns(2)

    with left:

        insight(
            "Option 1 — Launch the dashboard pilot",
            "Operationalize executive and operational "
            "reporting using the available information, "
            "with clear limitations and future HMIS integration. "
            "This provides earlier management visibility "
            "but risks reliance on incomplete indicators."
        )

    with right:

        insight(
            "Option 2 — Improve data collection first",
            "Prioritize standardized classifications, "
            "consistent timestamps and cross-department "
            "information flows before operational reporting. "
            "This strengthens reliability but delays "
            "management visibility.",
            AMBER
        )

    st.caption(
        "The teaching case establishes a first-year pilot "
        "budget ceiling of PKR 1.5 million. This prototype "
        "illustrates the information trade-off without "
        "selecting an investment option."
    )

    # --------------------------------------------------------
    # Downloads
    # --------------------------------------------------------

    section(
        "Management reports",
        "Export aggregate observations and reporting "
        "requirements for further review."
    )

    report = f"""
GHURKI TRUST TEACHING HOSPITAL
GASTROENTEROLOGY DEPARTMENT
MANAGEMENT REPORTING PROTOTYPE

Reporting period:
{start_date} to {end_date}

DOCUMENTARY COVERAGE
--------------------
Selected inpatient records: {admission_count}
Selected OPD prescriptions: {opd_count}
Selected investigation reports: {diagnostic_count}

CORE MANAGEMENT INDICATORS
--------------------------
General OPD attendance:
Case study estimate: 20-30 patients per day.
Workbook-reported figure: {fmt(reported_opd, 0)} per day.

Inpatient admission volume:
{admission_count} sampled admission records.
Complete departmental admission volume is unavailable.

Recorded admission classification:
Elective: {elective_count} ({fmt(elective_pct, 2, "%")})
Emergency: {emergency_count} ({fmt(emergency_pct, 2, "%")})
Actual admission source distribution is unavailable.

OPD waiting time:
Unavailable. Registration and consultation-start
timestamps are not supplied.

Indicative OPD-to-admission duration:
Matched records: {matched_count}
Mean: {fmt(proxy_mean, 2, " hours")}
Median: {fmt(proxy_median, 2, " hours")}
Minimum: {fmt(proxy_min * 60, 1, " minutes")}
Maximum: {fmt(proxy_max, 2, " hours")}
These are proxy durations, not validated process times.

Diagnostic turnaround:
Available reports: {diagnostic_count}
Patients represented: {diagnostic_patients}
Laboratory observed mean:
{fmt(laboratory["Total Hours"].mean(), 2, " hours")}
Radiology observed mean:
{fmt(radiology["Total Hours"].mean(), 2, " hours")}
Department-wide turnaround is not established.

Sample field completeness:
{fmt(overall_completeness, 2, "%")}
Completed field opportunities: {quality_completed}
Expected applicable field opportunities: {quality_expected}
Prototype-defined assessment, not an official HMIS audit.

CLASSIFICATION REVIEW
---------------------
Potential classification inconsistencies (ER-origin notes): {conflict_count}
Potential inconsistency proportion: {fmt(conflict_pct, 2, "%")}
After-hours elective admissions: {after_hours_count}
Share of all selected admissions: {fmt(after_hours_pct, 2, "%")}
Share of selected elective admissions: {fmt(after_hours_elective_pct, 2, "%")}
Admission type and admission source are distinct.
Distinct records flagged: {review_count}

After-hours admission is a review criterion,
not proof of misclassification.

The medical officer's estimate of 60-70% ER origin
is an unverified interview estimate.

SUPPLEMENTARY INDICATORS
------------------------
Reported ward beds: {fmt(beds, 0)}
Reported average census: {fmt(reported_census, 0)}
Reported average occupancy: {fmt(reported_occupancy, 1, "%")}
Mean sampled length of stay: {fmt(average_los, 2, " days")}
Median sampled length of stay: {fmt(median_los, 2, " days")}
Recorded improved outcomes: {fmt(improved_pct, 2, "%")}
Reported weekly endoscopies: {fmt(endoscopies, 0)}

LIMITATIONS
-----------
This report is based on an incomplete documentary sample
and reported departmental figures.

It does not represent live or complete hospital performance.
The underlying measurement period of reported averages
is unspecified.

Production implementation requires validated data,
consistent event timestamps and direct HMIS integration.

STRATEGIC CONTEXT
-----------------
Ghurki Trust Teaching Hospital:
Building Visibility or Building Reliability?

The teaching case presents a choice between launching
the dashboard pilot and improving data reliability first.

This report does not select either investment option.

Generated: {datetime.now().strftime("%d %b %Y, %H:%M")}
"""

    d1, d2, d3 = st.columns(3)

    with d1:

        st.download_button(
            label="Download management summary",
            data=report,
            file_name="GTTH_Management_Summary.txt",
            mime="text/plain",
            use_container_width=True
        )

    with d2:

        st.download_button(
            label="Download data quality report",
            data=quality_display.to_csv(index=False),
            file_name="GTTH_Data_Quality.csv",
            mime="text/csv",
            use_container_width=True
        )

    with d3:

        st.download_button(
            label="Download KPI readiness matrix",
            data=readiness.to_csv(index=False),
            file_name="GTTH_KPI_Readiness.csv",
            mime="text/csv",
            use_container_width=True
        )

    # --------------------------------------------------------
    # Full KPI dictionary
    # --------------------------------------------------------

    section(
        "KPI dictionary",
        "Complete operational definitions, formulas, "
        "sources, frequencies and limitations."
    )

    for index in range(len(KPI_DEFINITIONS)):
        explain_kpi(index)


# ============================================================
# 15. FOOTER
# ============================================================

render_html(
    """
    <div class="dashboard-footer">
        <strong>
            Ghurki Trust Teaching Hospital |
            Gastroenterology Department
        </strong><br>
        Academic management reporting prototype<br>
        Case context: Building Visibility or Building Reliability?<br>
        Sources: Photographed discharge summaries, OPD prescriptions,
        laboratory and radiology reports, handwritten departmental
        figures and the accompanying teaching case.<br>
        Historical documentary evidence only.
        Not a live HMIS, clinical decision-support system
        or validated hospital performance report.
    </div>
    """
)
