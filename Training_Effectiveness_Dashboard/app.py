import io
from urllib.error import URLError

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from scipy import stats
import streamlit as st

# ==========================================================
# PAGE CONFIGURATION & STYLING
# ==========================================================

st.set_page_config(
    page_title="2026 Training Effectiveness Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
    .stApp {
        background: linear-gradient(
            135deg,
            #FFF8EE 0%,
            #FDE8EE 32%,
            #EFE6FA 68%,
            #E4EEFC 100%
        );
        color: #1E1B4B;
    }
    [data-testid="stSidebar"] {
        background: rgba(255, 255, 255, 0.78);
        backdrop-filter: blur(8px);
        border-right: 1px solid rgba(68, 53, 245, 0.14);
    }
    div[data-testid="stMetric"] {
        background: rgba(255, 255, 255, 0.85);
        border: 1px solid rgba(68, 53, 245, 0.16);
        border-radius: 12px;
        padding: 14px 18px;
        box-shadow: 0 2px 10px rgba(49, 46, 129, 0.05);
    }
    div[data-testid="stMetric"] label {
        color: #4338CA !important;
        font-weight: 600;
    }
    h1, h2, h3 {
        color: #1E1B4B;
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
    }
    .stTabs [data-baseweb="tab"] {
        background-color: rgba(255, 255, 255, 0.72);
        border-radius: 8px 8px 0 0;
        padding: 8px 16px;
        color: #312E81;
        font-weight: 600;
    }
    .stTabs [aria-selected="true"] {
        background-color: #4435F5 !important;
        color: #FFFFFF !important;
    }
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

# ==========================================================
# CONSTANTS & MAPPINGS
# ==========================================================

WORKBOOK_URL = (
    "https://raw.githubusercontent.com/"
    "ruankellertavares/Data-Science-Portfolio/"
    "main/data/2026_Training_Effectiveness_Dashboard.xlsx"
)
LOCAL_FALLBACK_PATHS = [
    "data/2026_Training_Effectiveness_Dashboard.xlsx",
    "2026_Training_Effectiveness_Dashboard.xlsx",
]

INDIGO = "#312E81"
PURPLE = "#4435F5"
PERIWINKLE = "#7C6FF6"
LAVENDER = "#B8A9E8"
CORAL = "#D96B52"
TEAL = "#0D9488"

SPECIALIST_NAME_MAP = {
    "Specialist A": "Morgan",
    "Specialist B": "Taylor",
    "Specialist C": "Jordan",
    "Specialist D": "Parker",
    "Specialist E": "Sarah",
    "Specialist F": "Cameron",
    "Specialist G": "Eddie",
}

POLICY_GROUP_MAP = {
    "Policy A": "Child Safety",
    "Policy B": "Hostile Speech",
    "Policy C": "Porn",
    "Policy D": "Violent & Graphic Content",
    "Policy E": "Human Exploitation",
    "Policy F": "Cybersecurity",
    "Policy G": "Suicide & Self-Injury",
}

SPECIALIST_COLOURS = {
    "Morgan": "#4435F5",
    "Taylor": "#008CBA",
    "Jordan": "#00A6A6",
    "Parker": "#4C9F70",
    "Sarah": "#D69E2E",
    "Cameron": "#E07A5F",
    "Eddie": "#C05A8E",
}

POLICY_COLOURS = {
    "Child Safety": "#4435F5",
    "Hostile Speech": "#008CBA",
    "Porn": "#00A6A6",
    "Violent & Graphic Content": "#4C9F70",
    "Human Exploitation": "#D69E2E",
    "Cybersecurity": "#E07A5F",
    "Suicide & Self-Injury": "#C05A8E",
}

MONTH_ORDER = [
    "January", "February", "March", "April",
    "May", "June", "July", "August",
    "September", "October", "November", "December",
]
MONTH_TO_NUM = {m: i + 1 for i, m in enumerate(MONTH_ORDER)}

REQUIRED_SHEETS = [
    "Annual Overview",
    "Specialist Monthly",
    "Specialist Yearly",
    "Policy Monthly",
    "Policy Yearly",
    "Reviewer Annual Summary",
    "PIP Analysis",
    "Weekly PIP Assessments",
    "Authority Retention",
    "Data Dictionary",
] + MONTH_ORDER


# ==========================================================
# DATA LOADING & NORMALISATION
# ==========================================================

def to_bool(series: pd.Series) -> pd.Series:
    return (
        series.fillna(False)
        .astype(str)
        .str.strip()
        .str.lower()
        .isin(["true", "1", "yes"])
    )


def map_labels(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if "Enablement_Specialist" in out.columns:
        out["Enablement_Specialist"] = (
            out["Enablement_Specialist"]
            .astype(str)
            .str.strip()
            .replace(SPECIALIST_NAME_MAP)
        )
    if "Policy_Group" in out.columns:
        out["Policy_Group"] = (
            out["Policy_Group"]
            .astype(str)
            .str.strip()
            .replace(POLICY_GROUP_MAP)
        )
    return out


def open_excel_source() -> tuple[pd.ExcelFile, str]:
    for path in LOCAL_FALLBACK_PATHS:
        try:
            return pd.ExcelFile(path, engine="openpyxl"), f"Local file ({path})"
        except FileNotFoundError:
            continue
    try:
        return pd.ExcelFile(WORKBOOK_URL, engine="openpyxl"), "GitHub raw workbook"
    except Exception as exc:
        raise RuntimeError(
            f"Could not open workbook from local paths or GitHub URL ({WORKBOOK_URL}): {exc}"
        ) from exc


@st.cache_data(show_spinner="Loading 2026 Training Effectiveness workbook...")
def load_workbook_data() -> dict:
    xl, source_label = open_excel_source()
    missing_sheets = [s for s in REQUIRED_SHEETS if s not in xl.sheet_names]
    if missing_sheets:
        raise ValueError(f"Workbook is missing expected sheets: {missing_sheets}")

    sheets = {name: xl.parse(name) for name in REQUIRED_SHEETS}

    # Combine January-December monthly sheets into canonical 797-row reviewer-month table
    monthly_frames = []
    for month_name in MONTH_ORDER:
        m_df = sheets[month_name].copy()
        if "Month" not in m_df.columns:
            m_df["Month"] = month_name
        if "Month_Number" not in m_df.columns:
            m_df["Month_Number"] = MONTH_TO_NUM[month_name]
        monthly_frames.append(m_df)

    reviewer_months = pd.concat(monthly_frames, ignore_index=True)
    reviewer_months = map_labels(reviewer_months)
    reviewer_months["Year"] = pd.to_numeric(reviewer_months["Year"], errors="coerce").fillna(2026).astype(int)
    reviewer_months["Month_Number"] = pd.to_numeric(reviewer_months["Month_Number"], errors="coerce").astype(int)
    reviewer_months["Month"] = reviewer_months["Month"].astype(str).str.strip()
    reviewer_months["Monthly_Exam_Score_Percent"] = pd.to_numeric(
        reviewer_months["Monthly_Exam_Score_Percent"], errors="coerce"
    )
    reviewer_months["AI_Coaching_Score_Adjustment"] = pd.to_numeric(
        reviewer_months.get("AI_Coaching_Score_Adjustment", 0), errors="coerce"
    ).fillna(0.0)
    reviewer_months["Consecutive_Low_Scores"] = pd.to_numeric(
        reviewer_months.get("Consecutive_Low_Scores", 0), errors="coerce"
    ).fillna(0).astype(int)

    reviewer_months["_Pre_Existing_Authority"] = to_bool(reviewer_months["Pre_Existing_Authority"])
    reviewer_months["_Initial_PIP_Cohort"] = to_bool(reviewer_months["Initial_PIP_Cohort"])
    reviewer_months["_AI_Coaching_Active"] = to_bool(reviewer_months["AI_Coaching_Active"])
    reviewer_months["_Initial_Authority"] = to_bool(reviewer_months["Initial_Authority_Achieved"])
    reviewer_months["_Authority_Active_Raw"] = to_bool(reviewer_months["Authority_Active"])
    reviewer_months["_Current_Authority"] = to_bool(reviewer_months["Current_Authority_Active"])
    reviewer_months["_PIP_Trigger"] = to_bool(reviewer_months["PIP_Trigger"])
    reviewer_months["_PIP_Pending"] = to_bool(reviewer_months["PIP_Pending"])
    reviewer_months["PIP_ID_Clean"] = (
        reviewer_months["PIP_ID"].fillna("").astype(str).str.strip()
    )
    reviewer_months["Reason_for_Low_Performance"] = (
        reviewer_months["Reason_for_Low_Performance"].fillna("None (Score >= 90%)").astype(str).str.strip()
    )
    reviewer_months.loc[
        reviewer_months["Reason_for_Low_Performance"] == "",
        "Reason_for_Low_Performance",
    ] = "None (Score >= 90%)"

    # Map all summary sheets consistently
    annual_overview = sheets["Annual Overview"].copy()
    specialist_monthly = map_labels(sheets["Specialist Monthly"])
    specialist_yearly = map_labels(sheets["Specialist Yearly"])
    policy_monthly = map_labels(sheets["Policy Monthly"])
    policy_yearly = map_labels(sheets["Policy Yearly"])
    reviewer_summary = map_labels(sheets["Reviewer Annual Summary"])
    pip_analysis = map_labels(sheets["PIP Analysis"])
    weekly_pip = map_labels(sheets["Weekly PIP Assessments"])
    authority_retention = sheets["Authority Retention"].copy()
    data_dictionary = sheets["Data Dictionary"].copy()

    # Clean PIP tables
    pip_analysis["PIP_ID"] = pip_analysis["PIP_ID"].astype(str).str.strip()
    pip_analysis["Trigger_Month_Num"] = pip_analysis["Trigger_Month"].map(MONTH_TO_NUM)
    pip_analysis["PIP_Start_Month_Num"] = pip_analysis["PIP_Start_Month"].map(MONTH_TO_NUM)
    pip_analysis["_Repeat_PIP"] = to_bool(pip_analysis["Repeat_PIP"])

    weekly_pip["PIP_ID"] = weekly_pip["PIP_ID"].astype(str).str.strip()
    weekly_pip["Attempt_Number"] = pd.to_numeric(weekly_pip["Attempt_Number"], errors="coerce").astype(int)
    weekly_pip["Assessment_Score_Percent"] = pd.to_numeric(
        weekly_pip["Assessment_Score_Percent"], errors="coerce"
    )
    weekly_pip["Trigger_Month_Num"] = weekly_pip["Trigger_Month"].map(MONTH_TO_NUM)
    weekly_pip["PIP_Start_Month_Num"] = weekly_pip["PIP_Start_Month"].map(MONTH_TO_NUM)

    # Precompute latest attempt per PIP_ID from Weekly PIP Assessments
    latest_weekly_attempts = (
        weekly_pip.sort_values(["PIP_ID", "Attempt_Number"])
        .drop_duplicates("PIP_ID", keep="last")
        .rename(
            columns={
                "Assessment_Week": "Latest_Assessment_Week",
                "Attempt_Number": "Latest_Attempt_Number",
                "Assessment_Score_Percent": "Latest_PIP_Assessment_Score",
                "Assessment_Outcome": "Latest_Attempt_Outcome",
            }
        )
    )

    pip_enriched = pip_analysis.merge(
        latest_weekly_attempts[
            [
                "PIP_ID",
                "Latest_Assessment_Week",
                "Latest_Attempt_Number",
                "Latest_PIP_Assessment_Score",
                "Latest_Attempt_Outcome",
            ]
        ],
        on="PIP_ID",
        how="left",
    )

    return {
        "source_label": source_label,
        "reviewer_months": reviewer_months,
        "annual_overview": annual_overview,
        "specialist_monthly": specialist_monthly,
        "specialist_yearly": specialist_yearly,
        "policy_monthly": policy_monthly,
        "policy_yearly": policy_yearly,
        "reviewer_summary": reviewer_summary,
        "pip_analysis": pip_enriched,
        "weekly_pip": weekly_pip,
        "authority_retention": authority_retention,
        "data_dictionary": data_dictionary,
    }


def apply_plotly_theme(fig: go.Figure, height: int = 420) -> go.Figure:
    fig.update_layout(
        paper_bgcolor="rgba(255,255,255,0.82)",
        plot_bgcolor="rgba(255,255,255,0.65)",
        font=dict(color=INDIGO, family="sans-serif"),
        title_font=dict(size=16, color=INDIGO),
        height=height,
        margin=dict(l=40, r=25, t=55, b=40),
    )
    fig.update_xaxes(showgrid=True, gridcolor="rgba(49,46,129,0.08)")
    fig.update_yaxes(showgrid=True, gridcolor="rgba(49,46,129,0.08)")
    return fig


# ==========================================================
# LOAD DATA
# ==========================================================

try:
    data_bundle = load_workbook_data()
except Exception as load_err:
    st.error(f"Failed to load 2026 Training Effectiveness Dashboard workbook: {load_err}")
    st.stop()

df_all = data_bundle["reviewer_months"]
df_spec_monthly = data_bundle["specialist_monthly"]
df_spec_yearly = data_bundle["specialist_yearly"]
df_pol_monthly = data_bundle["policy_monthly"]
df_pol_yearly = data_bundle["policy_yearly"]
df_rev_summary = data_bundle["reviewer_summary"]
df_pip = data_bundle["pip_analysis"]
df_weekly_pip = data_bundle["weekly_pip"]
df_auth_ret = data_bundle["authority_retention"]
df_dict = data_bundle["data_dictionary"]


# ==========================================================
# SIDEBAR FILTERS & SESSION STATE MANAGEMENT
# ==========================================================

FILTER_DEFAULTS = {
    "filter_year": "All Years",
    "filter_month": "All Months",
    "filter_specialist": "All Specialists",
    "filter_policy": "All Policy Groups",
    "filter_reviewer": "All Reviewers",
}

for key, default_val in FILTER_DEFAULTS.items():
    if key not in st.session_state:
        st.session_state[key] = default_val


def reset_filters() -> None:
    for key, default_val in FILTER_DEFAULTS.items():
        st.session_state[key] = default_val


st.sidebar.header("Dashboard Filters")
st.sidebar.button("Clear All Filters", on_click=reset_filters, use_container_width=True)

year_options = ["All Years"] + sorted(df_all["Year"].unique().tolist())
selected_year = st.sidebar.selectbox("Year", year_options, key="filter_year")

month_options = ["All Months"] + [
    m for m in MONTH_ORDER if m in df_all["Month"].unique()
]
selected_month = st.sidebar.selectbox("Month", month_options, key="filter_month")

specialist_options = ["All Specialists"] + sorted(
    df_all["Enablement_Specialist"].unique().tolist()
)
selected_specialist = st.sidebar.selectbox(
    "Enablement Specialist", specialist_options, key="filter_specialist"
)

# Scope policy group & reviewer options cleanly while preserving valid current selection
scoped_for_options = df_all.copy()
if selected_specialist != "All Specialists":
    scoped_for_options = scoped_for_options[
        scoped_for_options["Enablement_Specialist"] == selected_specialist
    ]

policy_options = ["All Policy Groups"] + sorted(
    scoped_for_options["Policy_Group"].unique().tolist()
)
if st.session_state["filter_policy"] not in policy_options:
    st.session_state["filter_policy"] = "All Policy Groups"
selected_policy = st.sidebar.selectbox(
    "Policy Group", policy_options, key="filter_policy"
)

if selected_policy != "All Policy Groups":
    scoped_for_options = scoped_for_options[
        scoped_for_options["Policy_Group"] == selected_policy
    ]

reviewer_options = ["All Reviewers"] + sorted(
    scoped_for_options["Reviewer"].unique().tolist()
)
if st.session_state["filter_reviewer"] not in reviewer_options:
    st.session_state["filter_reviewer"] = "All Reviewers"
selected_reviewer = st.sidebar.selectbox(
    "Reviewer", reviewer_options, key="filter_reviewer"
)

st.sidebar.divider()
st.sidebar.markdown(
    f"**Data Source:** {data_bundle['source_label']}  \n"
    f"**Records:** {len(df_all):,} reviewer-months | {df_all['Reviewer'].nunique()} reviewers | "
    f"{df_all['Enablement_Specialist'].nunique()} specialists"
)

# Apply filters to create base_df (all months for selected entity) and filtered_df (including month)
base_df = df_all.copy()
if selected_year != "All Years":
    base_df = base_df[base_df["Year"] == selected_year]
if selected_specialist != "All Specialists":
    base_df = base_df[base_df["Enablement_Specialist"] == selected_specialist]
if selected_policy != "All Policy Groups":
    base_df = base_df[base_df["Policy_Group"] == selected_policy]
if selected_reviewer != "All Reviewers":
    base_df = base_df[base_df["Reviewer"] == selected_reviewer]

filtered_df = base_df.copy()
if selected_month != "All Months":
    filtered_df = filtered_df[filtered_df["Month"] == selected_month]

# Filter PIP tables consistently
pip_base = df_pip.copy()
weekly_pip_base = df_weekly_pip.copy()
if selected_specialist != "All Specialists":
    pip_base = pip_base[pip_base["Enablement_Specialist"] == selected_specialist]
    weekly_pip_base = weekly_pip_base[weekly_pip_base["Enablement_Specialist"] == selected_specialist]
if selected_policy != "All Policy Groups":
    pip_base = pip_base[pip_base["Policy_Group"] == selected_policy]
    weekly_pip_base = weekly_pip_base[weekly_pip_base["Policy_Group"] == selected_policy]
if selected_reviewer != "All Reviewers":
    pip_base = pip_base[pip_base["Reviewer"] == selected_reviewer]
    weekly_pip_base = weekly_pip_base[weekly_pip_base["Reviewer"] == selected_reviewer]


# ==========================================================
# HEADER
# ==========================================================

st.title("2026 Training Effectiveness Dashboard")
st.caption(
    "Reviewer Certification, Authority Retention, PIP Outcomes & AI Coaching Impact (2026)"
)

active_filter_badges = [
    f"{k.replace('filter_', '').title()}: {v}"
    for k, v in st.session_state.items()
    if k in FILTER_DEFAULTS and not str(v).startswith("All ")
]
if active_filter_badges:
    st.info("Active Filters: " + " | ".join(active_filter_badges))

if filtered_df.empty:
    st.warning("No reviewer-month records match the current filter combination. Clear or adjust filters.")
    st.stop()


# ==========================================================
# 01. DEPARTMENT OVERVIEW
# ==========================================================

st.divider()
st.header("01. Department Overview")

latest_filtered_status = (
    filtered_df.sort_values("Month_Number")
    .drop_duplicates("Reviewer", keep="last")
)

c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("Average Monthly Exam Score", f"{filtered_df['Monthly_Exam_Score_Percent'].mean():.2f}%")
c2.metric("Unique Reviewers", f"{filtered_df['Reviewer'].nunique()}")
c3.metric("Reviewer-Month Records", f"{len(filtered_df):,}")
c4.metric(
    "Basic Certification Rate",
    f"{(latest_filtered_status['Certification_Status'].eq('Certified').mean() * 100):.1f}%",
)
c5.metric(
    "Active Authority Rate",
    f"{(filtered_df['_Current_Authority'].mean() * 100):.1f}%",
)

dept_trend = (
    base_df.groupby(["Month_Number", "Month"], as_index=False)
    .agg(
        Average_Score=("Monthly_Exam_Score_Percent", "mean"),
        Active_Authority_Rate=("_Current_Authority", lambda s: s.mean() * 100),
        Certification_Rate=("Certification_Status", lambda s: s.eq("Certified").mean() * 100),
        Reviewers_Monitored=("Reviewer", "nunique"),
    )
    .sort_values("Month_Number")
)

col_ov1, col_ov2 = st.columns(2)
with col_ov1:
    fig_dept_score = px.line(
        dept_trend,
        x="Month",
        y="Average_Score",
        markers=True,
        title="Monthly Average Exam Score Trend",
        color_discrete_sequence=[PURPLE],
        category_orders={"Month": MONTH_ORDER},
    )

    fig_dept_score.add_hline(
        y=90,
        line_dash="dash",
        line_color=CORAL,
        annotation_text="90% Certification / Retention"
    )

    fig_dept_score.add_vline(
        x="July",
        line_dash="dot",
        line_color=TEAL
    )

    fig_dept_score.add_annotation(
        x="July",
        y=1.02,
        xref="x",
        yref="paper",
        text="AI Coaching Launch",
        showarrow=False,
        font=dict(color=TEAL)
    )

    fig_dept_score.update_yaxes(
        range=[82, 100],
        title="Average Exam Score (%)"
    )

    st.plotly_chart(
        apply_plotly_theme(fig_dept_score),
        use_container_width=True
    )
with col_ov2:
    fig_dept_auth = px.line(
        dept_trend,
        x="Month",
        y=["Certification_Rate", "Active_Authority_Rate"],
        markers=True,
        title="Certification & Active Authority Rates by Month",
        color_discrete_map={
            "Certification_Rate": PURPLE,
            "Active_Authority_Rate": TEAL,
        },
        category_orders={"Month": MONTH_ORDER},
    )
    fig_dept_auth.update_yaxes(range=[50, 105], title="Rate (%)")
    st.plotly_chart(apply_plotly_theme(fig_dept_auth), use_container_width=True)


# ==========================================================
# 02. ENABLEMENT SPECIALIST PERFORMANCE
# ==========================================================

st.divider()
st.header("02. Enablement Specialist Performance")

if selected_reviewer != "All Reviewers":
    rev_spec = filtered_df["Enablement_Specialist"].iloc[0]
    rev_pol = filtered_df["Policy_Group"].iloc[0]
    st.info(
        f"Reviewer filter active (**{selected_reviewer}** — assigned to **{rev_spec}**, "
        f"**{rev_pol}**). Showing {selected_reviewer}'s trajectory below instead of full-team specialist comparisons."
    )
    fig_rev_spec = px.line(
        base_df.sort_values("Month_Number"),
        x="Month",
        y="Monthly_Exam_Score_Percent",
        markers=True,
        title=f"{selected_reviewer} Monthly Score under {rev_spec} ({rev_pol})",
        color_discrete_sequence=[SPECIALIST_COLOURS.get(rev_spec, PURPLE)],
        category_orders={"Month": MONTH_ORDER},
    )
    fig_rev_spec.add_hline(y=90, line_dash="dash", line_color=CORAL)
    fig_rev_spec.update_yaxes(range=[75, 102], title="Exam Score (%)")
    st.plotly_chart(apply_plotly_theme(fig_rev_spec, height=360), use_container_width=True)
else:
    spec_monthly_filtered = filtered_df.groupby(
        ["Month_Number", "Month", "Enablement_Specialist", "Policy_Group"], as_index=False
    ).agg(
        Reviewers_Monitored=("Reviewer", "nunique"),
        Average_Exam_Score=("Monthly_Exam_Score_Percent", "mean"),
        Basic_Certification_Rate=("Certification_Status", lambda s: s.eq("Certified").mean() * 100),
        Active_Authority_Rate=("_Current_Authority", lambda s: s.mean() * 100),
        PIP_Triggers=("_PIP_Trigger", "sum"),
    ).sort_values("Month_Number")

    if selected_month == "All Months":
        fig_spec_line = px.line(
            spec_monthly_filtered,
            x="Month",
            y="Average_Exam_Score",
            color="Enablement_Specialist",
            markers=True,
            color_discrete_map=SPECIALIST_COLOURS,
            hover_data=["Policy_Group", "Reviewers_Monitored", "Active_Authority_Rate"],
            title="Monthly Average Exam Score by Enablement Specialist",
            category_orders={"Month": MONTH_ORDER},
        )
        fig_spec_line.add_hline(y=90, line_dash="dash", line_color=CORAL, annotation_text="90% Threshold")
        fig_spec_line.update_yaxes(range=[82, 101], title="Average Score (%)")
        st.plotly_chart(apply_plotly_theme(fig_spec_line, height=450), use_container_width=True)

    spec_summary_filtered = (
        filtered_df.groupby(["Enablement_Specialist", "Policy_Group"], as_index=False)
        .agg(
            Unique_Reviewers=("Reviewer", "nunique"),
            Reviewer_Months=("Reviewer", "size"),
            Average_Exam_Score=("Monthly_Exam_Score_Percent", "mean"),
            Active_Authority_Rate=("_Current_Authority", lambda s: s.mean() * 100),
            PIP_Triggers=("_PIP_Trigger", "sum"),
        )
        .sort_values("Average_Exam_Score", ascending=False)
    )

    col_sp1, col_sp2 = st.columns(2)
    with col_sp1:
        fig_sp_bar = px.bar(
            spec_summary_filtered,
            x="Enablement_Specialist",
            y="Average_Exam_Score",
            color="Enablement_Specialist",
            color_discrete_map=SPECIALIST_COLOURS,
            text=spec_summary_filtered["Average_Exam_Score"].round(2),
            title=f"Average Exam Score by Specialist ({selected_month})",
        )
        fig_sp_bar.add_hline(y=90, line_dash="dash", line_color=CORAL)
        fig_sp_bar.update_layout(showlegend=False)
        fig_sp_bar.update_yaxes(range=[80, 102], title="Average Score (%)")
        st.plotly_chart(apply_plotly_theme(fig_sp_bar, height=380), use_container_width=True)

    with col_sp2:
        fig_sp_auth = px.bar(
            spec_summary_filtered,
            x="Enablement_Specialist",
            y="Active_Authority_Rate",
            color="Enablement_Specialist",
            color_discrete_map=SPECIALIST_COLOURS,
            text=spec_summary_filtered["Active_Authority_Rate"].round(1),
            title=f"Active Authority Rate by Specialist ({selected_month})",
        )
        fig_sp_auth.update_layout(showlegend=False)
        fig_sp_auth.update_yaxes(range=[0, 108], title="Active Authority Rate (%)")
        st.plotly_chart(apply_plotly_theme(fig_sp_auth, height=380), use_container_width=True)

    st.dataframe(
        spec_summary_filtered.round(2),
        use_container_width=True,
        hide_index=True,
    )


# ==========================================================
# 03. POLICY GROUP PERFORMANCE
# ==========================================================

st.divider()
st.header("03. Policy Group Performance")

if selected_reviewer != "All Reviewers":
    rev_pol = filtered_df["Policy_Group"].iloc[0]
    st.info(
        f"Reviewer filter active (**{selected_reviewer}** — **{rev_pol}**). "
        f"Showing {rev_pol} benchmark metrics for {selected_reviewer}."
    )

pol_summary = (
    filtered_df.groupby(["Policy_Group", "Enablement_Specialist"], as_index=False)
    .agg(
        Unique_Reviewers=("Reviewer", "nunique"),
        Reviewer_Months=("Reviewer", "size"),
        Average_Exam_Score=("Monthly_Exam_Score_Percent", "mean"),
        Basic_Certification_Rate=("Certification_Status", lambda s: s.eq("Certified").mean() * 100),
        Active_Authority_Rate=("_Current_Authority", lambda s: s.mean() * 100),
        Total_PIP_Triggers=("_PIP_Trigger", "sum"),
    )
    .sort_values("Average_Exam_Score", ascending=False)
)

col_pg1, col_pg2 = st.columns([1.2, 1])
with col_pg1:
    fig_pol = px.bar(
        pol_summary,
        x="Policy_Group",
        y="Average_Exam_Score",
        color="Policy_Group",
        color_discrete_map=POLICY_COLOURS,
        text=pol_summary["Average_Exam_Score"].round(2),
        title=f"Average Exam Score by Policy Group ({selected_month})",
    )
    fig_pol.add_hline(y=90, line_dash="dash", line_color=CORAL)
    fig_pol.update_layout(showlegend=False, xaxis_title="")
    fig_pol.update_yaxes(range=[80, 102], title="Average Score (%)")
    st.plotly_chart(apply_plotly_theme(fig_pol, height=390), use_container_width=True)

with col_pg2:
    low_reasons = filtered_df[filtered_df["Monthly_Exam_Score_Percent"] < 90]
    if not low_reasons.empty:
        reason_counts = (
            low_reasons.groupby(["Policy_Group", "Reason_for_Low_Performance"], as_index=False)
            .size()
            .rename(columns={"size": "Low_Score_Count"})
        )
        fig_reasons = px.bar(
            reason_counts,
            x="Policy_Group",
            y="Low_Score_Count",
            color="Reason_for_Low_Performance",
            barmode="stack",
            color_discrete_sequence=[PURPLE, PERIWINKLE, CORAL, TEAL],
            title="Root Causes of Scores Below 90% by Policy Group",
        )
        fig_reasons.update_layout(xaxis_title="", legend_title="Root Cause")
        st.plotly_chart(apply_plotly_theme(fig_reasons, height=390), use_container_width=True)
    else:
        st.success("No exam scores below 90% in the selected slice.")

st.dataframe(pol_summary.round(2), use_container_width=True, hide_index=True)


# ==========================================================
# 04. INDIVIDUAL REVIEWER PERFORMANCE
# ==========================================================

st.divider()
st.header("04. Individual Reviewer Performance")

if selected_reviewer != "All Reviewers":
    rev_history = base_df.sort_values("Month_Number").copy()
    rev_latest = rev_history.iloc[-1]

    r1, r2, r3, r4, r5 = st.columns(5)
    r1.metric("Reviewer", selected_reviewer)
    r2.metric("Specialist / Policy", f"{rev_latest['Enablement_Specialist']} ({rev_latest['Policy_Group']})")
    r3.metric("Mean Exam Score (2026)", f"{rev_history['Monthly_Exam_Score_Percent'].mean():.2f}%")
    r4.metric("Certification Status", rev_latest["Certification_Status"])
    r5.metric(
        "Authority Status",
        "Active" if rev_latest["_Current_Authority"] else "Inactive",
    )

    fig_rev_traj = px.line(
        rev_history,
        x="Month",
        y="Monthly_Exam_Score_Percent",
        markers=True,
        title=f"{selected_reviewer} — Monthly Exam Score Progression (2026)",
        color_discrete_sequence=[PURPLE],
        category_orders={"Month": MONTH_ORDER},
    )
    fig_rev_traj.add_hline(y=90, line_dash="dash", line_color=CORAL, annotation_text="90% Retention")
    fig_rev_traj.add_hline(y=95, line_dash="dot", line_color=TEAL, annotation_text="95% Initial Authority")
    fig_rev_traj.update_yaxes(range=[75, 102], title="Monthly Exam Score (%)")
    st.plotly_chart(apply_plotly_theme(fig_rev_traj, height=400), use_container_width=True)

    st.subheader(f"{selected_reviewer} — Monthly Exam Log")
    st.dataframe(
        rev_history[
            [
                "Month",
                "Monthly_Exam_Score_Percent",
                "AI_Coaching_Active",
                "AI_Coaching_Score_Adjustment",
                "Reason_for_Low_Performance",
                "Certification_Status",
                "Initial_Authority_Achieved",
                "Current_Authority_Active",
                "Consecutive_Low_Scores",
                "PIP_Trigger",
                "PIP_ID_Clean",
                "Authority_Status_Change",
            ]
        ].rename(columns={"PIP_ID_Clean": "PIP_ID"}),
        use_container_width=True,
        hide_index=True,
    )
else:
    rev_table = (
        filtered_df.groupby(["Reviewer", "Enablement_Specialist", "Policy_Group"], as_index=False)
        .agg(
            Months_Shown=("Month", "nunique"),
            Avg_Score=("Monthly_Exam_Score_Percent", "mean"),
            Min_Score=("Monthly_Exam_Score_Percent", "min"),
            Max_Score=("Monthly_Exam_Score_Percent", "max"),
            PIP_Triggers=("_PIP_Trigger", "sum"),
        )
    )
    latest_per_rev = (
        filtered_df.sort_values("Month_Number")
        .drop_duplicates("Reviewer", keep="last")[
            ["Reviewer", "Certification_Status", "_Initial_Authority", "_Current_Authority"]
        ]
        .rename(
            columns={
                "_Initial_Authority": "Initial_Authority",
                "_Current_Authority": "Current_Authority_Active",
            }
        )
    )
    rev_table = rev_table.merge(latest_per_rev, on="Reviewer", how="left").sort_values(
        "Avg_Score", ascending=False
    )

    fig_rev_dist = px.histogram(
        rev_table,
        x="Avg_Score",
        nbins=15,
        color="Enablement_Specialist",
        color_discrete_map=SPECIALIST_COLOURS,
        title=f"Distribution of Reviewer Average Scores ({selected_month})",
    )
    fig_rev_dist.add_vline(x=90, line_dash="dash", line_color=CORAL, annotation_text="90% Threshold")
    fig_rev_dist.update_xaxes(title="Average Exam Score (%)")
    st.plotly_chart(apply_plotly_theme(fig_rev_dist, height=370), use_container_width=True)

    st.dataframe(rev_table.round(2), use_container_width=True, hide_index=True)


# ==========================================================
# 05. BASIC CERTIFICATION & 06. ACTIVE AUTHORITY RETENTION
# ==========================================================

st.divider()
col_sec5, col_sec6 = st.columns(2)

with col_sec5:
    st.header("05. Basic Certification")
    cert_latest = (
        filtered_df.sort_values("Month_Number")
        .drop_duplicates("Reviewer", keep="last")
        .groupby("Enablement_Specialist", as_index=False)
        .agg(
            Certified=("Certification_Status", lambda s: s.eq("Certified").sum()),
            Total=("Reviewer", "nunique"),
        )
    )
    cert_latest["Not Certified"] = cert_latest["Total"] - cert_latest["Certified"]
    cert_long = cert_latest.melt(
        id_vars="Enablement_Specialist",
        value_vars=["Certified", "Not Certified"],
        var_name="Status",
        value_name="Reviewers",
    )
    fig_cert = px.bar(
        cert_long,
        x="Enablement_Specialist",
        y="Reviewers",
        color="Status",
        barmode="stack",
        color_discrete_map={"Certified": PURPLE, "Not Certified": LAVENDER},
        title=f"Basic Certification Status ({selected_month})",
    )
    st.plotly_chart(apply_plotly_theme(fig_cert, height=380), use_container_width=True)

with col_sec6:
    st.header("06. Active Authority Retention")
    auth_latest = (
        filtered_df.sort_values("Month_Number")
        .drop_duplicates("Reviewer", keep="last")
        .groupby("Enablement_Specialist", as_index=False)
        .agg(
            Active_Authority=("_Current_Authority", "sum"),
            Total=("Reviewer", "nunique"),
        )
    )
    auth_latest["Retention_Rate"] = (
        auth_latest["Active_Authority"] / auth_latest["Total"].replace(0, np.nan) * 100
    ).fillna(0)

    fig_auth = px.bar(
        auth_latest,
        x="Enablement_Specialist",
        y="Retention_Rate",
        color="Enablement_Specialist",
        color_discrete_map=SPECIALIST_COLOURS,
        text=auth_latest["Retention_Rate"].round(1),
        title=f"Latest Active Authority Rate ({selected_month})",
    )
    fig_auth.update_layout(showlegend=False)
    fig_auth.update_yaxes(range=[0, 108], title="Active Authority (%)")
    st.plotly_chart(apply_plotly_theme(fig_auth, height=380), use_container_width=True)

with st.expander("View Authority Retention Summary Table (Workbook Reference)"):
    st.dataframe(df_auth_ret, use_container_width=True, hide_index=True)


# ==========================================================
# 07. PIP MANAGEMENT
# ==========================================================

st.divider()
st.header("07. PIP Management")
st.caption(
    "Integrates PIP Analysis and Weekly PIP Assessments. PIP assessment scores (pass > 95%, max 3 attempts) "
    "are kept distinct from monthly exam scores (threshold >= 90%)."
)

if selected_month != "All Months":
    # Match PIPs triggered OR started in the selected month, while clearly distinguishing PIP_Start_Month
    pip_view = pip_base[
        (pip_base["Trigger_Month"] == selected_month)
        | (pip_base["PIP_Start_Month"] == selected_month)
    ].copy()
else:
    pip_view = pip_base.copy()

p1, p2, p3, p4, p5 = st.columns(5)
p1.metric("PIP Cases in View", len(pip_view))
p2.metric("Successful PIPs", int((pip_view["PIP_Status"] == "Successful").sum()))
p3.metric("Failed PIPs", int((pip_view["PIP_Status"] == "Failed").sum()))
p4.metric("Repeat PIPs", int(pip_view["_Repeat_PIP"].sum()))
p5.metric(
    "Mean Final PIP Assessment",
    f"{pip_view['Final_Assessment_Score'].mean():.2f}%" if not pip_view.empty else "N/A",
)

if not pip_view.empty:
    col_pip1, col_pip2 = st.columns(2)
    with col_pip1:
        pip_outcome_spec = (
            pip_view.groupby(["Enablement_Specialist", "PIP_Status"], as_index=False)
            .size()
            .rename(columns={"size": "Cases"})
        )
        fig_pip_bar = px.bar(
            pip_outcome_spec,
            x="Enablement_Specialist",
            y="Cases",
            color="PIP_Status",
            barmode="stack",
            color_discrete_map={"Successful": TEAL, "Failed": CORAL},
            title=f"PIP Outcomes by Specialist ({selected_month})",
        )
        st.plotly_chart(apply_plotly_theme(fig_pip_bar, height=370), use_container_width=True)

    with col_pip2:
        weekly_filtered = weekly_pip_base[
            weekly_pip_base["PIP_ID"].isin(pip_view["PIP_ID"])
        ].copy()
        attempt_summary = (
            weekly_filtered.groupby(["Attempt_Number", "Assessment_Outcome"], as_index=False)
            .size()
            .rename(columns={"size": "Assessments"})
        )
        fig_attempts = px.bar(
            attempt_summary,
            x="Attempt_Number",
            y="Assessments",
            color="Assessment_Outcome",
            barmode="group",
            color_discrete_map={"Successful": TEAL, "Unsuccessful": CORAL},
            title="Weekly PIP Assessment Outcomes by Attempt (1 to 3)",
        )
        fig_attempts.update_xaxes(dtick=1, title="Attempt Number")
        st.plotly_chart(apply_plotly_theme(fig_attempts, height=370), use_container_width=True)

    st.subheader("PIP Case Summary (PIP Analysis + Latest Weekly Attempt)")
    st.dataframe(
        pip_view[
            [
                "PIP_ID",
                "Reviewer",
                "Enablement_Specialist",
                "Policy_Group",
                "Trigger_Month",
                "PIP_Start_Month",
                "Repeat_PIP",
                "Total_Assessment_Attempts",
                "First_Assessment_Score",
                "Final_Assessment_Score",
                "Latest_Attempt_Number",
                "Latest_Attempt_Outcome",
                "PIP_Status",
                "Authority_Outcome",
            ]
        ].sort_values(["PIP_Start_Month", "PIP_ID"]),
        use_container_width=True,
        hide_index=True,
    )

    with st.expander("View Attempt-by-Attempt Weekly PIP Assessment Log"):
        st.dataframe(
            weekly_filtered.sort_values(["PIP_ID", "Attempt_Number"]),
            use_container_width=True,
            hide_index=True,
        )
else:
    st.info("No PIP cases triggered or started in the selected filter slice.")


# ==========================================================
# 08. TRAINING EFFECTIVENESS AND AI COACHING
# ==========================================================

st.divider()
st.header("08. Training Effectiveness and AI Coaching")
st.caption(
    "AI coaching launched in July 2026 (Months 7–12). Pre-AI baseline covers January–June 2026 (Months 1–6)."
)

pre_ai_df = base_df[base_df["Month_Number"] <= 6]
post_ai_df = base_df[base_df["Month_Number"] >= 7]

a1, a2, a3, a4 = st.columns(4)
pre_mean = pre_ai_df["Monthly_Exam_Score_Percent"].mean() if not pre_ai_df.empty else np.nan
post_mean = post_ai_df["Monthly_Exam_Score_Percent"].mean() if not post_ai_df.empty else np.nan
delta_mean = post_mean - pre_mean if pd.notna(pre_mean) and pd.notna(post_mean) else np.nan

a1.metric("Pre-AI Mean Score (Jan–Jun)", f"{pre_mean:.2f}%" if pd.notna(pre_mean) else "N/A")
a2.metric("AI Coaching Mean Score (Jul–Dec)", f"{post_mean:.2f}%" if pd.notna(post_mean) else "N/A")
a3.metric(
    "Mean Score Shift",
    f"{delta_mean:+.2f} pp" if pd.notna(delta_mean) else "N/A",
)
a4.metric(
    "AI Coaching Records in View",
    f"{int(filtered_df['_AI_Coaching_Active'].sum()):,} / {len(filtered_df):,}",
)

ai_monthly = (
    base_df.groupby(["Month_Number", "Month", "_AI_Coaching_Active"], as_index=False)
    .agg(
        Average_Score=("Monthly_Exam_Score_Percent", "mean"),
        Mean_Adjustment=("AI_Coaching_Score_Adjustment", "mean"),
        PIP_Triggers=("_PIP_Trigger", "sum"),
    )
    .sort_values("Month_Number")
)
ai_monthly["Coaching_Phase"] = np.where(
    ai_monthly["_AI_Coaching_Active"], "AI Coaching Active (Jul–Dec)", "Pre-AI Baseline (Jan–Jun)"
)

fig_ai = px.bar(
    ai_monthly,
    x="Month",
    y="Average_Score",
    color="Coaching_Phase",
    color_discrete_map={
        "Pre-AI Baseline (Jan–Jun)": PERIWINKLE,
        "AI Coaching Active (Jul–Dec)": PURPLE,
    },
    text=ai_monthly["Average_Score"].round(2),
    title="Pre-AI vs. AI Coaching Monthly Exam Score Progression",
    category_orders={"Month": MONTH_ORDER},
)
fig_ai.add_hline(y=90, line_dash="dash", line_color=CORAL)
fig_ai.update_yaxes(range=[82, 100], title="Average Exam Score (%)")
st.plotly_chart(apply_plotly_theme(fig_ai, height=390), use_container_width=True)


# ==========================================================
# 09. STATISTICAL FINDINGS
# ==========================================================



st.divider()
st.header("09. Statistical Findings")
st.caption(
    "Department-wide statistical analysis across the full 2026 dataset "
    "(91 reviewers and 797 reviewer-month records)."
)

# --------------------------------------------------
# 1. Paired t-test: Pre-AI vs AI Coaching
# --------------------------------------------------

pre_rev = (
    df_all[df_all["Month_Number"] <= 6]
    .groupby("Reviewer")["Monthly_Exam_Score_Percent"]
    .mean()
)

post_rev = (
    df_all[df_all["Month_Number"] >= 7]
    .groupby("Reviewer")["Monthly_Exam_Score_Percent"]
    .mean()
)

paired = pd.DataFrame({
    "pre": pre_rev,
    "post": post_rev
}).dropna()

diffs = paired["post"] - paired["pre"]

t_stat, p_ttest = stats.ttest_rel(
    paired["post"],
    paired["pre"]
)

cohens_d = diffs.mean() / diffs.std(ddof=1)


# --------------------------------------------------
# 2. Kruskal-Wallis: Performance across specialists
# --------------------------------------------------

rev_means = df_all.groupby(
    ["Enablement_Specialist", "Reviewer"],
    as_index=False
)["Monthly_Exam_Score_Percent"].mean()

spec_groups = [
    grp["Monthly_Exam_Score_Percent"].values
    for _, grp in rev_means.groupby("Enablement_Specialist")
]

kw_h, kw_p = stats.kruskal(*spec_groups)


# --------------------------------------------------
# 3. Spearman: Senior vs newer reviewers
# --------------------------------------------------

rev_tenure = df_all.groupby("Reviewer", as_index=False).agg(
    Months_Monitored=("Month_Number", "count"),
    Mean_Score=("Monthly_Exam_Score_Percent", "mean"),
    Pre_Existing=("_Pre_Existing_Authority", "first"),
)

sp_r, sp_p = stats.spearmanr(
    rev_tenure["Months_Monitored"],
    rev_tenure["Mean_Score"]
)


# --------------------------------------------------
# 4. Mann-Whitney U: Authority cohorts
# --------------------------------------------------

pre_existing_scores = rev_tenure.loc[
    rev_tenure["Pre_Existing"] == True,
    "Mean_Score"
]

new_authority_scores = rev_tenure.loc[
    rev_tenure["Pre_Existing"] == False,
    "Mean_Score"
]

mw_u, mw_p = stats.mannwhitneyu(
    pre_existing_scores,
    new_authority_scores,
    alternative="two-sided"
)


# --------------------------------------------------
# 5. Compare actual authority cohort performance
# --------------------------------------------------

pre_existing_average = pre_existing_scores.mean()
new_authority_average = new_authority_scores.mean()

pre_existing_median = pre_existing_scores.median()
new_authority_median = new_authority_scores.median()

average_score_difference = (
    pre_existing_average - new_authority_average
)

if average_score_difference > 0:
    better_average_group = "Pre-existing authority holders"
elif average_score_difference < 0:
    better_average_group = "New to authority"
else:
    better_average_group = "Both groups have the same average"

if pre_existing_median > new_authority_median:
    better_median_group = "Pre-existing authority holders"
elif new_authority_median > pre_existing_median:
    better_median_group = "New to authority"
else:
    better_median_group = "Both groups have the same median"


# --------------------------------------------------
# 6. Build authority cohort summary
# --------------------------------------------------

cohort_summary = pd.DataFrame([
    {
        "Reviewer Group": "Pre-existing authority",
        "Reviewers": len(pre_existing_scores),
        "Average Months Monitored": rev_tenure.loc[
            rev_tenure["Pre_Existing"] == True,
            "Months_Monitored"
        ].mean(),
        "Average Exam Score": pre_existing_average,
        "Median Exam Score": pre_existing_median,
    },
    {
        "Reviewer Group": "New to authority",
        "Reviewers": len(new_authority_scores),
        "Average Months Monitored": rev_tenure.loc[
            rev_tenure["Pre_Existing"] == False,
            "Months_Monitored"
        ].mean(),
        "Average Exam Score": new_authority_average,
        "Median Exam Score": new_authority_median,
    },
])


# --------------------------------------------------
# 7. Statistical KPI cards
# --------------------------------------------------

s1, s2, s3, s4 = st.columns(4)

s1.metric(
    "AI Coaching Improvement",
    f"{diffs.mean():+.2f}%",
    f"n = {len(paired)} | p = {p_ttest:.4g}"
)

s2.metric(
    "Specialist Differences",
    f"H = {kw_h:.4f}",
    f"p = {kw_p:.4f}"
)

s3.metric(
    "Senior vs Newer Reviewers",
    f"r = {sp_r:.4f}",
    f"p = {sp_p:.4f}"
)

s4.metric(
    "Authority Cohort Comparison",
    f"U = {mw_u:.1f}",
    f"p = {mw_p:.4f}"
)


# --------------------------------------------------
# 8. Paired t-test explanation
# --------------------------------------------------

with st.expander(
    "Paired t-test | Did reviewers improve after AI coaching?"
):
    st.markdown("""
    **What are we trying to find out?**

    Did reviewers achieve higher average exam scores after the AI
    coaching tool was introduced in July 2026?

    **Why are we comparing these results?**

    We compare each reviewer's average exam score from January to June
    with their average score from July to December. This allows us to
    examine how performance changed for the same reviewers.

    **What did we find?**
    """)

    st.write(
        f"Reviewers improved by {diffs.mean():.2f}% on average "
        f"({len(paired)} paired reviewers). "
        "The improvement is unlikely to be a coincidence."
        if p_ttest < 0.05
        else
        f"The average change was {diffs.mean():.2f}%. "
        "The results do not provide clear evidence of an improvement."
    )

    st.markdown("""
    **What does this mean for management?**

    The results show an improvement in exam scores after the AI coaching
    tool was introduced. Other factors may also have contributed, so
    the test alone cannot establish that AI coaching caused the improvement.
    """)


# --------------------------------------------------
# 9. Kruskal-Wallis explanation
# --------------------------------------------------

with st.expander(
    "Kruskal-Wallis | Do results differ between specialists?"
):
    st.markdown("""
    **What are we trying to find out?**

    Do reviewers supported by different Enablement Specialists achieve
    different average exam results?

    **Why are we comparing these results?**

    We compare reviewer-level average scores across all seven
    Enablement Specialist groups. This helps us understand whether
    performance patterns vary between the groups.

    **What did we find?**
    """)

    st.write(f"H = {kw_h:.4f} | p = {kw_p:.4f}")

    st.write(
        "We found no clear evidence of a difference in reviewer scores "
        "across the seven specialist groups."
        if kw_p >= 0.05
        else
        "The results indicate differences in reviewer scores across "
        "the specialist groups."
    )

    st.markdown("""
    **What does this mean for management?**

    The results do not provide enough evidence to conclude that one
    specialist group performs differently from another. This does not
    prove that all groups perform identically.
    """)


# --------------------------------------------------
# 10. Spearman explanation
# --------------------------------------------------

with st.expander(
    "Spearman | Senior reviewers vs newer reviewers: does time in the role relate to performance?"
):
    st.markdown("""
    **What are we trying to find out?**

    Do senior reviewers, who have been in the role longer, tend to achieve
    higher or lower average exam scores than newer reviewers?

    **Why are we comparing these results?**

    We compare the number of months each reviewer has been monitored
    since starting with their average exam score.

    For this analysis, senior reviewers are those with longer monitoring
    histories in the 2026 dataset, while newer reviewers have shorter
    monitoring histories. This helps us understand whether time in the
    role is associated with better or worse exam performance.

    **What did we find?**
    """)

    st.write(
        f"Relationship between time in the role and exam scores: "
        f"r = {sp_r:.4f} | {len(rev_tenure)} reviewers | p = {sp_p:.4f}"
    )

    if sp_p < 0.05:
        st.write(
            "We found evidence of a relationship between time in the role "
            "and average exam scores."
        )
    else:
        st.write(
            "We found no clear relationship between time in the role "
            "and average exam scores. In this dataset, senior reviewers "
            "do not automatically achieve higher or lower scores than "
            "newer reviewers."
        )

    st.markdown("""
    **What does this mean for management?**

    Time in the role does not necessarily translate into better exam
    performance. Newer reviewers can achieve similar results to more
    experienced colleagues. Management should focus on actual performance,
    consistency and individual development needs rather than tenure alone.
    """)


# --------------------------------------------------
# 11. Mann-Whitney U: Authority cohort comparison
# --------------------------------------------------

with st.expander(
    "Mann-Whitney U | Do reviewers with pre-existing authority perform differently from those new to authority?"
):
    st.markdown("""
    **What are we trying to find out?**

    Do reviewers who already held authority and reviewers who obtained
    authority during 2026 achieve different average exam results?

    **Why are we comparing these results?**

    We compare two separate groups identified by the dataset's
    pre-existing authority field:

    - Pre-existing authority: reviewers flagged as already holding authority.
    - New to authority: reviewers not flagged as already holding authority.

    This is a comparison of authority status, not a confirmed comparison
    of senior employees against new hires.

    **What did we find?**
    """)

    st.write(
        f"U = {mw_u:.1f} | {len(rev_tenure)} reviewers | p = {mw_p:.4f}"
    )

    if mw_p < 0.05:
        st.write(
            "We found a difference between the two groups' exam score "
            "distributions. The results are unlikely to be explained by "
            "random variation alone."
        )
    else:
        st.write(
            "We found no clear evidence of a difference between the two "
            "groups' exam score distributions."
        )

    st.markdown("""
    **What does this mean for management?**

    Comparing the actual scores of both groups helps management
    understand which group achieved higher results and whether either
    group may benefit from additional development or support.
    """)

    # ----------------------------------------------
    # Authority Cohort Performance Comparison
    # ----------------------------------------------

    st.markdown("#### Authority Cohort Performance Comparison")

    st.caption(
        "Actual average and median exam scores for both authority groups. "
        "Higher scores indicate higher average exam performance."
    )

    st.dataframe(
        cohort_summary.style.format({
            "Average Months Monitored": "{:.1f}",
            "Average Exam Score": "{:.2f}%",
            "Median Exam Score": "{:.2f}%",
        }),
        use_container_width=True,
        hide_index=True,
        column_config={
            "Reviewer Group": st.column_config.TextColumn(
                "Reviewer Group",
                width="medium"
            ),
            "Reviewers": st.column_config.NumberColumn(
                "Reviewers",
                width="small"
            ),
            "Average Months Monitored": st.column_config.NumberColumn(
                "Average Months Monitored",
                width="medium",
                format="%.1f"
            ),
            "Average Exam Score": st.column_config.NumberColumn(
                "Average Exam Score",
                width="medium",
                format="%.2f%%"
            ),
            "Median Exam Score": st.column_config.NumberColumn(
                "Median Exam Score",
                width="medium",
                format="%.2f%%"
            ),
        }
    )

    st.markdown("**What do the results show?**")

    st.write(
        f"**Higher average exam score:** {better_average_group}"
    )

    st.write(
        f"**Average score difference:** "
        f"{abs(average_score_difference):.2f}%"
    )

    st.write(
        f"**Higher median exam score:** {better_median_group}"
    )

    if mw_p < 0.05:
        st.caption(
            "The Mann-Whitney U test found evidence of a difference "
            "between the two score distributions. The averages and "
            "medians show the direction of the observed group differences."
        )
    else:
        st.caption(
            "The observed averages and medians describe the groups, "
            "but the Mann-Whitney U test did not find clear evidence "
            "of a difference between their score distributions."
        )


# --------------------------------------------------
# 12. Statistical summary table
# --------------------------------------------------

stats_summary_table = pd.DataFrame([
    {
        "Statistical Test": "Paired t-test",
        "What it investigates": (
            "Whether the same reviewers improved after AI coaching was introduced."
        ),
        "Sample": f"{len(paired)} paired reviewers",
        "Test Result": f"t = {t_stat:.4f}, d = {cohens_d:.3f}",
        "p-value": "< .001" if p_ttest < 0.001 else f"{p_ttest:.4f}",
        "Conclusion": (
            "Scores increased after AI coaching was introduced."
            if p_ttest < 0.05
            else "No clear evidence of a score change."
        ),
    },
    {
        "Statistical Test": "Kruskal-Wallis",
        "What it investigates": (
            "Whether average reviewer scores differ across the seven specialist groups."
        ),
        "Sample": f"{len(rev_means)} reviewers",
        "Test Result": f"H = {kw_h:.4f}",
        "p-value": f"{kw_p:.4f}",
        "Conclusion": (
            "No clear evidence of differences between specialist groups."
            if kw_p >= 0.05
            else "Evidence of differences between specialist groups."
        ),
    },
    {
        "Statistical Test": "Spearman Correlation",
        "What it investigates": (
            "Whether senior reviewers with longer monitoring histories tend "
            "to achieve higher or lower average scores than newer reviewers."
        ),
        "Sample": f"{len(rev_tenure)} reviewers",
        "Test Result": f"r = {sp_r:.4f}",
        "p-value": f"{sp_p:.4f}",
        "Conclusion": (
            "No clear relationship between time in the role and exam scores."
            if sp_p >= 0.05
            else "Evidence of a relationship between time in the role and exam scores."
        ),
    },
    {
        "Statistical Test": "Mann-Whitney U",
        "What it investigates": (
            "Whether score distributions differ between pre-existing "
            "authority holders and reviewers new to authority."
        ),
        "Sample": f"{len(rev_tenure)} reviewers",
        "Test Result": f"U = {mw_u:.1f}",
        "p-value": f"{mw_p:.4f}",
        "Conclusion": (
            "The two authority groups show a difference in score distributions."
            if mw_p < 0.05
            else "No clear evidence of a difference between the two groups."
        ),
    },
])

st.markdown("#### Statistical Test Summary")

# Use st.table so the full text is displayed without requiring a click.
# Apply wrapping and top alignment to make longer explanations readable.

st.markdown(
    """
    <style>
    div[data-testid="stTable"] table {
        width: 100%;
        table-layout: fixed;
    }

    div[data-testid="stTable"] th,
    div[data-testid="stTable"] td {
        white-space: normal !important;
        overflow-wrap: anywhere !important;
        word-break: normal !important;
        vertical-align: top !important;
        padding: 10px 12px !important;
    }

    div[data-testid="stTable"] th {
        text-align: left !important;
    }
    </style>
    """,
    unsafe_allow_html=True
)

st.table(stats_summary_table)

st.caption(
    "A p-value below 0.05 is treated as evidence of a difference or "
    "relationship. Statistical results should be interpreted alongside "
    "the actual reviewer scores and operational context."
)


# ==========================================================
# 10. MANAGEMENT INSIGHTS AND COMMENTARY
# ==========================================================

st.divider()
st.header("10. Management Insights and Commentary")

# Determine reference month for flags
ref_month_num = (
    MONTH_TO_NUM[selected_month]
    if selected_month != "All Months"
    else int(filtered_df["Month_Number"].max())
)
ref_month_name = MONTH_ORDER[ref_month_num - 1]

# Flag 1: Latest monthly exam score below 90% in the selected/latest month
latest_exam_slice = (
    filtered_df.sort_values("Month_Number")
    .drop_duplicates("Reviewer", keep="last")
)
flag_low_score = latest_exam_slice[
    latest_exam_slice["Monthly_Exam_Score_Percent"] < 90
].copy()

# Flag 2: Inactive authority in the selected/latest month
flag_inactive_auth = latest_exam_slice[
    ~latest_exam_slice["_Current_Authority"]
].copy()

# Flag 3: Latest recorded assessment attempt for a PIP started in the selected month being unsuccessful
if selected_month != "All Months":
    pip_started_slice = pip_base[pip_base["PIP_Start_Month"] == selected_month].copy()
else:
    pip_started_slice = pip_base.copy()

flag_failed_pip_attempt = pip_started_slice[
    pip_started_slice["Latest_Attempt_Outcome"] == "Unsuccessful"
].copy()

m1, m2, m3 = st.columns(3)
m1.metric(
    f"Flag 1: Exam < 90% ({ref_month_name})",
    len(flag_low_score),
    "Requires coaching follow-up",
    delta_color="inverse",
)
m2.metric(
    f"Flag 2: Inactive Authority ({ref_month_name})",
    len(flag_inactive_auth),
    "Not authorized for live review",
    delta_color="inverse",
)
m3.metric(
    f"Flag 3: Unsuccessful Latest PIP Attempt ({selected_month})",
    len(flag_failed_pip_attempt),
    "PIP started in selected period",
    delta_color="inverse",
)

st.markdown(
    f"""
    **Executive Commentary ({selected_month} | {selected_specialist} | {selected_policy}):**
    - **Assessment Performance:** Across the active filter slice, the average exam score is **{filtered_df['Monthly_Exam_Score_Percent'].mean():.2f}%** across **{filtered_df['Reviewer'].nunique()}** unique reviewers.
    - **Root Cause Focus:** Where scores fell below 90%, primary drivers are policy misunderstanding and delayed policy updates; targeted pre-exam briefings and AI coaching directly address both gaps.
    - **PIP & Authority Governance:** PIP outcomes are evaluated strictly on the **latest recorded weekly assessment attempt** (>95% pass threshold, up to 3 attempts) for PIPs started in the selected period so historical resolved cases do not trigger false alerts.
    """
)

tab_f1, tab_f2, tab_f3 = st.tabs(
    [
        f"Exam Score < 90% ({len(flag_low_score)})",
        f"Inactive Authority ({len(flag_inactive_auth)})",
        f"Unsuccessful Latest PIP Attempt ({len(flag_failed_pip_attempt)})",
    ]
)

with tab_f1:
    if not flag_low_score.empty:
        st.dataframe(
            flag_low_score[
                [
                    "Reviewer",
                    "Enablement_Specialist",
                    "Policy_Group",
                    "Month",
                    "Monthly_Exam_Score_Percent",
                    "Reason_for_Low_Performance",
                    "Consecutive_Low_Scores",
                    "Current_Authority_Active",
                ]
            ].sort_values("Monthly_Exam_Score_Percent"),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.success(f"No reviewers scored below 90% in {ref_month_name} for this filter selection.")

with tab_f2:
    if not flag_inactive_auth.empty:
        st.dataframe(
            flag_inactive_auth[
                [
                    "Reviewer",
                    "Enablement_Specialist",
                    "Policy_Group",
                    "Month",
                    "Monthly_Exam_Score_Percent",
                    "Certification_Status",
                    "Initial_Authority_Achieved",
                    "Authority_Status_Change",
                ]
            ].sort_values(["Enablement_Specialist", "Reviewer"]),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.success(f"All monitored reviewers hold active authority in {ref_month_name} for this selection.")

with tab_f3:
    if not flag_failed_pip_attempt.empty:
        st.dataframe(
            flag_failed_pip_attempt[
                [
                    "PIP_ID",
                    "Reviewer",
                    "Enablement_Specialist",
                    "Policy_Group",
                    "Trigger_Month",
                    "PIP_Start_Month",
                    "Latest_Assessment_Week",
                    "Latest_Attempt_Number",
                    "Latest_PIP_Assessment_Score",
                    "Latest_Attempt_Outcome",
                    "PIP_Status",
                ]
            ].sort_values(["PIP_Start_Month", "PIP_ID"]),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.success("No PIPs started in the selected period have an unsuccessful latest assessment attempt.")


# ==========================================================
# FOOTER
# ==========================================================

st.divider()
st.caption(
    "2026 Training Effectiveness Dashboard | Portfolio Project by Ruan Keller Tavares | "
    "Built with Python, Streamlit, Pandas, SciPy & Plotly"
)
