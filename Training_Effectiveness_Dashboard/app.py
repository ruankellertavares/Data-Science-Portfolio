import io
import warnings
from urllib.error import URLError

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ============================================================
# 2026 TRAINING EFFECTIVENESS DASHBOARD
# Source of truth: validated Excel workbook in GitHub
# ============================================================

st.set_page_config(
    page_title="2026 Training Effectiveness Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ------------------------------------------------------------
# CONFIGURATION
# ------------------------------------------------------------

WORKBOOK_URL = (
    "https://raw.githubusercontent.com/"
    "ruankellertavares/Data-Science-Portfolio/"
    "refs/heads/main/data/"
    "2026_Training_Effectiveness_Dashboard.xlsx"
)

PURPLE = "#4435F5"
PERIWINKLE = "#9184F5"
LAVENDER = "#C5B3DF"
PEACH = "#F5C9AE"
PINK = "#E8B9CE"
SKY = "#C7DDF2"
DARK = "#29264A"
MUTED = "#6F6B83"
GREEN = "#3D8B72"
AMBER = "#C58B35"
RED = "#C75B62"

SPECIALIST_NAMES = {
    "Specialist A": "Specialist Morgan",
    "Specialist B": "Specialist Taylor",
    "Specialist C": "Specialist Jordan",
    "Specialist D": "Specialist Parker",
    "Specialist E": "Specialist Sarah",
    "Specialist F": "Specialist Cameron",
    "Specialist G": "Specialist Eddie",
}

POLICY_NAMES = {
    "Policy A": "Child Safety",
    "Policy B": "Hostile Speech",
    "Policy C": "Porn",
    "Policy D": "Violent & Graphic Content",
    "Policy E": "Human Exploitation",
    "Policy F": "Cybersecurity",
    "Policy G": "Suicide & Self-Injury",
}

MONTH_ORDER = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December",
]

SPECIALIST_COLOURS = {
    "Specialist Morgan": "#4435F5",
    "Specialist Taylor": "#008CBA",
    "Specialist Jordan": "#00A6A6",
    "Specialist Parker": "#4C9F70",
    "Specialist Sarah": "#D69E2E",
    "Specialist Cameron": "#E07A5F",
    "Specialist Eddie": "#C05A8E",
}

# Validated findings from the supplied applied-statistics work.
# These are displayed as validated results, not recalculated from
# whichever interactive filter happens to be selected.
VALIDATED_STATISTICS = [
    {
        "Analysis": "Paired before-and-after comparison",
        "Result": "Mean change: +4.63 percentage points",
        "Statistic": "n = 64, p < 0.001, Cohen's d = 1.215",
        "Interpretation": "A statistically significant improvement with a large effect size.",
    },
    {
        "Analysis": "Kruskal-Wallis group comparison",
        "Result": "H = 9.1726",
        "Statistic": "p = 0.1641",
        "Interpretation": "No statistically significant difference between the compared groups.",
    },
    {
        "Analysis": "Spearman relationship",
        "Result": "r = -0.2197",
        "Statistic": "p = 0.0364",
        "Interpretation": "A weak negative association that is statistically significant.",
    },
    {
        "Analysis": "Mann-Whitney comparison",
        "Result": "p = 0.1328",
        "Statistic": "Not statistically significant",
        "Interpretation": "The compared distributions do not show a statistically significant difference.",
    },
]

# ------------------------------------------------------------
# STYLING
# ------------------------------------------------------------

st.markdown(
    """
    <style>
    .stApp {
        background: linear-gradient(
            110deg,
            #fff1e8 0%,
            #f8e5e9 30%,
            #eee7f6 65%,
            #e5f0fa 100%
        );
        color: #29264A;
    }
    [data-testid="stHeader"] {
        background: rgba(255,255,255,0.12);
    }
    [data-testid="stSidebar"] {
        background: rgba(255,255,255,0.78);
        border-right: 1px solid rgba(68,53,245,0.12);
    }
    [data-testid="stMetric"] {
        background: rgba(255,255,255,0.72);
        border: 1px solid rgba(68,53,245,0.12);
        padding: 14px 16px;
        border-radius: 14px;
        box-shadow: 0 3px 14px rgba(48,39,91,0.05);
    }
    div[data-testid="stVerticalBlockBorderWrapper"] {
        background: rgba(255,255,255,0.50);
        border-radius: 14px;
    }
    h1, h2, h3 {
        color: #29264A;
    }
    .section-note {
        color: #6F6B83;
        font-size: 0.92rem;
        margin-top: -0.35rem;
        margin-bottom: 0.8rem;
    }
    .insight-box {
        background: rgba(255,255,255,0.78);
        border-left: 4px solid #9184F5;
        border-radius: 10px;
        padding: 0.85rem 1rem;
        margin: 0.5rem 0 1rem 0;
    }
    .small-muted {
        color: #6F6B83;
        font-size: 0.82rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# ------------------------------------------------------------
# DATA LOADING AND VALIDATION
# ------------------------------------------------------------

MONTHLY_SHEETS = MONTH_ORDER
REQUIRED_MONTHLY_COLUMNS = [
    "Year",
    "Month_Number",
    "Month",
    "Reviewer",
    "Enablement_Specialist",
    "Policy_Group",
    "Monthly_Exam_Score_Percent",
    "PIP_ID",
]

REQUIRED_PIP_COLUMNS = [
    "PIP_ID",
    "Reviewer",
    "Enablement_Specialist",
    "Policy_Group",
    "PIP_Start_Month",
    "Total_Assessment_Attempts",
    "First_Assessment_Score",
    "Final_Assessment_Score",
    "PIP_Status",
    "Authority_Outcome",
]

REQUIRED_WEEKLY_COLUMNS = [
    "PIP_ID",
    "Reviewer",
    "Assessment_Week",
    "Attempt_Number",
    "Assessment_Score_Percent",
    "Assessment_Outcome",
    "PIP_Final_Status",
]


def to_bool(value):
    """Convert common spreadsheet boolean representations to True/False."""
    if pd.isna(value):
        return False
    if isinstance(value, (bool, np.bool_)):
        return bool(value)
    return str(value).strip().lower() in {"true", "1", "yes", "y"}


@st.cache_data(show_spinner="Loading and validating the Excel workbook...")
def load_workbook(url):
    """Load the complete workbook, preserving its separate analytical sheets."""
    workbook = pd.read_excel(url, sheet_name=None, engine="openpyxl")

    missing_sheets = [sheet for sheet in MONTHLY_SHEETS if sheet not in workbook]
    if missing_sheets:
        raise ValueError(f"Missing monthly worksheets: {missing_sheets}")

    monthly = pd.concat(
        [workbook[month].copy() for month in MONTHLY_SHEETS],
        ignore_index=True,
    )

    missing_columns = [
        column for column in REQUIRED_MONTHLY_COLUMNS
        if column not in monthly.columns
    ]
    if missing_columns:
        raise ValueError(f"Monthly data is missing columns: {missing_columns}")

    for sheet_name, required in [
        ("PIP Analysis", REQUIRED_PIP_COLUMNS),
        ("Weekly PIP Assessments", REQUIRED_WEEKLY_COLUMNS),
    ]:
        if sheet_name not in workbook:
            raise ValueError(f"Required worksheet not found: {sheet_name}")
        missing = [column for column in required if column not in workbook[sheet_name].columns]
        if missing:
            raise ValueError(f"{sheet_name} is missing columns: {missing}")

    return workbook, monthly


try:
    workbook, dashboard_df = load_workbook(WORKBOOK_URL)
except Exception as error:
    st.error("The Excel workbook could not be loaded from GitHub.")
    st.exception(error)
    st.info(
        "Check that 2026_Training_Effectiveness_Dashboard.xlsx is committed "
        "inside the repository's data folder and that the raw workbook URL is accessible."
    )
    st.stop()

# Prepare the monthly reviewer data. All certification and authority states are
# recalculated from the complete chronological monthly score history before any
# interactive dashboard filters are applied. The source workbook is not changed.
dashboard_df["Year"] = pd.to_numeric(dashboard_df["Year"], errors="coerce")
dashboard_df["Month_Number"] = pd.to_numeric(
    dashboard_df["Month_Number"], errors="coerce"
)
dashboard_df["Monthly_Exam_Score_Percent"] = pd.to_numeric(
    dashboard_df["Monthly_Exam_Score_Percent"], errors="coerce"
)

BOOL_COLUMNS = [
    "Pre_Existing_Authority",
    "Initial_PIP_Cohort",
    "AI_Coaching_Active",
]
for column in BOOL_COLUMNS:
    if column in dashboard_df.columns:
        dashboard_df[column] = dashboard_df[column].map(to_bool)

# Preserve the original monthly PIP identifier and AI coaching indicator.
if "AI_Coaching_Active" not in dashboard_df.columns:
    dashboard_df["AI_Coaching_Active"] = False
if "PIP_ID" not in dashboard_df.columns:
    dashboard_df["PIP_ID"] = np.nan

dashboard_df["Specialist_Source_ID"] = dashboard_df["Enablement_Specialist"]
dashboard_df["Policy_Source_ID"] = dashboard_df["Policy_Group"]
dashboard_df["Enablement_Specialist"] = (
    dashboard_df["Enablement_Specialist"].replace(SPECIALIST_NAMES)
)
dashboard_df["Policy_Group"] = dashboard_df["Policy_Group"].replace(POLICY_NAMES)
dashboard_df["_AI_Coaching"] = dashboard_df["AI_Coaching_Active"].map(to_bool)

# State-machine rules:
# - Basic certification is permanent after the first monthly score >= 90%.
# - A certified reviewer gains/re-gains authority at >= 95%.
# - Active authority is retained at >= 90% and lost below 90%.
# - Two consecutive monthly scores below 90% trigger a PIP.
# PIP assessment results do not automatically restore authority.
def calculate_reviewer_states(group):
    group = group.sort_values(["Year", "Month_Number"]).copy()
    certified = False
    authority_active = False
    ever_authority = False
    certification_month = None
    certification_attempts = np.nan
    consecutive_low = 0
    certification_status = []
    certification_months = []
    certification_attempt_counts = []
    initial_authority_events = []
    current_authority = []
    authority_changes = []
    consecutive_lows = []
    pip_triggers = []
    pip_pending = []
    ever_authority_values = []
    new_certifications = []

    for _, row in group.iterrows():
        score = row["Monthly_Exam_Score_Percent"]
        month = row["Month"]
        was_authority_active = authority_active
        gained_authority = False
        initial_authority_event = False
        lost_authority = False
        new_certification = False

        if pd.notna(score):
            if score < 90:
                consecutive_low += 1
            else:
                consecutive_low = 0

            if not certified and score >= 90:
                certified = True
                certification_month = month
                certification_attempts = len(certification_status) + 1
                new_certification = True

            if certified:
                if authority_active:
                    if score < 90:
                        authority_active = False
                        lost_authority = True
                elif score >= 95:
                    authority_active = True
                    gained_authority = True
                    initial_authority_event = not ever_authority
                    ever_authority = True

        trigger = consecutive_low >= 2 and consecutive_low == 2
        if lost_authority:
            change = "Authority Lost After Monthly Score Below 90%"
        elif gained_authority and ever_authority_values and ever_authority_values[-1]:
            change = "Authority Regained Through Monthly Exam"
        elif gained_authority:
            change = "Initial Authority Achieved"
        elif authority_active:
            change = "Authority Retained"
        else:
            change = "No Active Authority"

        certification_status.append("Certified" if certified else "Not Certified")
        certification_months.append(certification_month or "Not recorded")
        certification_attempt_counts.append(
            certification_attempts if certified else np.nan
        )
        initial_authority_events.append(initial_authority_event)
        current_authority.append(authority_active)
        authority_changes.append(change)
        consecutive_lows.append(consecutive_low)
        pip_triggers.append(trigger)
        pip_pending.append(False)
        ever_authority_values.append(ever_authority)
        new_certifications.append(new_certification)

    group["Certification_Status"] = certification_status
    group["Certification_Month"] = certification_months
    group["Certification_Attempts_To_Date"] = certification_attempt_counts
    group["Initial_Authority_Achieved"] = initial_authority_events
    group["Current_Authority_Active"] = current_authority
    group["Consecutive_Low_Scores"] = consecutive_lows
    group["PIP_Trigger"] = pip_triggers
    group["PIP_Pending"] = pip_pending
    group["Authority_Status_Change"] = authority_changes
    group["_Initial_Authority"] = group["Initial_Authority_Achieved"]
    group["_Current_Authority"] = group["Current_Authority_Active"]
    group["_PIP_Trigger"] = group["PIP_Trigger"]
    group["_PIP_Pending"] = group["PIP_Pending"]
    group["_Ever_Achieved_Authority"] = ever_authority_values
    group["_New_Certification"] = new_certifications
    return group


# Calculate each reviewer's certification and authority history separately.
# Using an explicit loop preserves the Reviewer column across Pandas versions.
reviewer_groups = []

for reviewer, reviewer_data in dashboard_df.groupby("Reviewer", sort=False):
    reviewer_data = reviewer_data.copy()
    reviewer_data["Reviewer"] = reviewer
    reviewer_groups.append(calculate_reviewer_states(reviewer_data))

if reviewer_groups:
    dashboard_df = pd.concat(reviewer_groups, ignore_index=True)
else:
    dashboard_df = dashboard_df.copy()

dashboard_df = dashboard_df.sort_values(
    ["Year", "Month_Number", "Reviewer"]
).reset_index(drop=True)

pip_df = workbook["PIP Analysis"].copy()
weekly_pip_df = workbook["Weekly PIP Assessments"].copy()

for frame in [pip_df, weekly_pip_df]:
    frame["Enablement_Specialist"] = frame["Enablement_Specialist"].replace(
        SPECIALIST_NAMES
    )
    frame["Policy_Group"] = frame["Policy_Group"].replace(POLICY_NAMES)

pip_df["Repeat_PIP"] = pip_df["Repeat_PIP"].map(to_bool)
pip_df["Monthly_Exam_Record_Available"] = pip_df[
    "Monthly_Exam_Record_Available"
].map(to_bool)

for column in [
    "Total_Assessment_Attempts",
    "First_Assessment_Score",
    "Final_Assessment_Score",
    "Successful_Assessment_Count",
]:
    if column in pip_df.columns:
        pip_df[column] = pd.to_numeric(pip_df[column], errors="coerce")

weekly_pip_df["Attempt_Number"] = pd.to_numeric(
    weekly_pip_df["Attempt_Number"], errors="coerce"
)
weekly_pip_df["Assessment_Score_Percent"] = pd.to_numeric(
    weekly_pip_df["Assessment_Score_Percent"], errors="coerce"
)

# Apply the agreed PIP assessment rule to the individual weekly attempts.
# Exactly 95% is unsuccessful. Only the first three attempts are eligible.
weekly_pip_df = weekly_pip_df.sort_values(
    ["PIP_ID", "Attempt_Number"]
).copy()
weekly_pip_df["Within_Three_Attempts"] = weekly_pip_df["Attempt_Number"] <= 3
weekly_pip_df["Assessment_Outcome"] = np.where(
    weekly_pip_df["Within_Three_Attempts"]
    & (weekly_pip_df["Assessment_Score_Percent"] > 95),
    "Successful",
    "Unsuccessful",
)
weekly_pip_df.loc[
    ~weekly_pip_df["Within_Three_Attempts"], "Assessment_Outcome"
] = "Outside Three Attempts"

weekly_pip_df["Assessment_Outcome"] = weekly_pip_df[
    "Assessment_Outcome"
].fillna("Unsuccessful")

weekly_pip_df["Assessment_Week"] = pd.to_datetime(
    weekly_pip_df["Assessment_Week"], errors="coerce"
)

# ------------------------------------------------------------
# HELPER FUNCTIONS
# ------------------------------------------------------------

def format_percent(value, decimals=1):
    if pd.isna(value):
        return "N/A"
    return f"{value:.{decimals}f}%"


def safe_mean(series):
    numeric = pd.to_numeric(series, errors="coerce").dropna()
    return numeric.mean() if len(numeric) else np.nan


def apply_plotly_theme(fig, height=380):
    fig.update_layout(
        template="plotly_white",
        height=height,
        paper_bgcolor="rgba(255,255,255,0.0)",
        plot_bgcolor="rgba(255,255,255,0.42)",
        font=dict(color=DARK, family="Arial", size=12),
        title_font=dict(color=DARK, size=17),
        legend_title_text="",
        margin=dict(l=20, r=20, t=55, b=35),
        hoverlabel=dict(bgcolor="white", font_color=DARK),
    )
    fig.update_xaxes(
        showgrid=False,
        linecolor="rgba(68,53,245,0.18)",
        tickfont=dict(color=DARK),
    )
    fig.update_yaxes(
        gridcolor="rgba(68,53,245,0.10)",
        zeroline=False,
        tickfont=dict(color=DARK),
    )
    return fig


def section_heading(title, note=None):
    st.subheader(title)
    if note:
        st.markdown(f'<div class="section-note">{note}</div>', unsafe_allow_html=True)


def show_insight(text):
    st.markdown(
        f'<div class="insight-box">{text}</div>',
        unsafe_allow_html=True,
    )


def add_month_axis(fig):
    fig.update_xaxes(
        categoryorder="array",
        categoryarray=MONTH_ORDER,
    )
    return fig


def reviewer_monthly_summary(data):
    return (
        data.groupby("Reviewer", as_index=False)
        .agg(
            Mean_Score=("Monthly_Exam_Score_Percent", "mean"),
            Months_Monitored=("Month", "nunique"),
            Specialist=("Enablement_Specialist", "last"),
            Policy=("Policy_Group", "last"),
            Basic_Certified=("Certification_Status", lambda x: (x == "Certified").any()),
            Current_Authority=("Current_Authority_Active", "last"),
            Ever_Achieved_Authority=("_Ever_Achieved_Authority", "max"),
            Pre_Existing_Authority=("Pre_Existing_Authority", "max"),
        )
    )


# ------------------------------------------------------------
# GLOBAL FILTERS
# ------------------------------------------------------------

st.title("2026 Training Effectiveness Dashboard")
st.caption(
    "A synthetic workforce training and quality analysis covering reviewer "
    "certification, authority, monthly performance, PIP outcomes and applied statistics."
)

with st.sidebar:
    st.header("Dashboard filters")

    selected_months = st.multiselect(
        "Months",
        options=MONTH_ORDER,
        default=MONTH_ORDER,
    )

    all_specialists = sorted(
        dashboard_df["Enablement_Specialist"].dropna().unique().tolist()
    )
    selected_specialists = st.multiselect(
        "Enablement Specialist",
        options=all_specialists,
        default=[],
    )

    all_reviewers = sorted(dashboard_df["Reviewer"].dropna().unique().tolist())
    selected_reviewers = st.multiselect(
        "Reviewer",
        options=all_reviewers,
        default=[],
    )

    st.divider()
    st.caption("The filters update the dashboard sections below.")

filtered_df = dashboard_df[
    dashboard_df["Month"].isin(selected_months)
].copy()

if selected_specialists:
    filtered_df = filtered_df[
        filtered_df["Enablement_Specialist"].isin(selected_specialists)
    ]

if selected_reviewers:
    filtered_df = filtered_df[
        filtered_df["Reviewer"].isin(selected_reviewers)
    ]

if not selected_months:
    st.warning("Select at least one month to display dashboard results.")
    st.stop()

filter_description = []
if selected_specialists:
    filter_description.append(", ".join(selected_specialists))
if selected_reviewers:
    filter_description.append(", ".join(selected_reviewers))
if selected_months != MONTH_ORDER:
    filter_description.append(", ".join(selected_months))

filter_note = (
    "Filters: " + " | ".join(filter_description)
    if filter_description
    else "Filters: All specialists, all reviewers and all months"
)

# Preserve the selected-month view while retaining each reviewer's full-year
# history for calculations that depend on the complete year.
period_df = dashboard_df[
    dashboard_df["Month"].isin(selected_months)
].copy()

if selected_specialists:
    period_df = period_df[
        period_df["Enablement_Specialist"].isin(selected_specialists)
    ]

if selected_reviewers:
    period_df = period_df[
        period_df["Reviewer"].isin(selected_reviewers)
    ]

reviewer_summary = reviewer_monthly_summary(period_df)

# Filter PIP data to match the selected reviewer and specialist filters.
filtered_pip_df = pip_df.copy()
filtered_weekly_pip_df = weekly_pip_df.copy()

if selected_specialists:
    filtered_pip_df = filtered_pip_df[
        filtered_pip_df["Enablement_Specialist"].isin(selected_specialists)
    ]
    filtered_weekly_pip_df = filtered_weekly_pip_df[
        filtered_weekly_pip_df["Enablement_Specialist"].isin(selected_specialists)
    ]

if selected_reviewers:
    filtered_pip_df = filtered_pip_df[
        filtered_pip_df["Reviewer"].isin(selected_reviewers)
    ]
    filtered_weekly_pip_df = filtered_weekly_pip_df[
        filtered_weekly_pip_df["Reviewer"].isin(selected_reviewers)
    ]

filtered_pip_df = filtered_pip_df[
    filtered_pip_df["PIP_Start_Month"].isin(selected_months)
].copy()

filtered_weekly_pip_df = filtered_weekly_pip_df[
    filtered_weekly_pip_df["PIP_ID"].isin(filtered_pip_df["PIP_ID"])
].copy()

# ------------------------------------------------------------
# SECTION 01: DEPARTMENT OVERVIEW
# ------------------------------------------------------------

### Code, part 2 of 4

Continue immediately after the final line of part 1.

```python
section_heading(
    "Department Overview",
    "A department-wide view of monthly training performance, certification and authority. "
    + filter_note,
)

overview_source = filtered_df.copy()

total_reviewers = overview_source["Reviewer"].nunique()
average_score = safe_mean(overview_source["Monthly_Exam_Score_Percent"])
active_authority_count = (
    overview_source.sort_values("Month_Number")
    .groupby("Reviewer")["Current_Authority_Active"]
    .last()
    .sum()
)
certified_count = (
    overview_source.groupby("Reviewer")["Certification_Status"]
    .apply(lambda x: (x == "Certified").any())
    .sum()
)

ov1, ov2, ov3, ov4 = st.columns(4)
ov1.metric("Reviewers in view", f"{total_reviewers:,}")
ov2.metric("Average exam score", format_percent(average_score))
ov3.metric("Basic certified reviewers", f"{int(certified_count):,}")
ov4.metric("Currently active authority", f"{int(active_authority_count):,}")

st.markdown("#### Department monthly performance")

overview_trend = (
    overview_source.groupby(["Month_Number", "Month"], as_index=False)
    .agg(
        Average_Exam_Score=("Monthly_Exam_Score_Percent", "mean"),
        Active_Authority_Rate=("Current_Authority_Active", "mean"),
        Certification_Rate=(
            "Certification_Status",
            lambda x: (x == "Certified").mean(),
        ),
    )
    .sort_values("Month_Number")
)

if not overview_trend.empty:
    fig_dept_score = px.line(
        overview_trend,
        x="Month",
        y="Average_Exam_Score",
        markers=True,
        title="Average monthly exam score",
    )
    fig_dept_score.update_traces(
        line=dict(color=PURPLE, width=3),
        marker=dict(size=8),
    )
    fig_dept_score.add_hline(
        y=90,
        line_dash="dash",
        line_color=AMBER,
        annotation_text="90% threshold",
    )
    fig_dept_score.add_vline(
        x="July",
        line_dash="dot",
        line_color=GREEN,
        annotation_text="AI Coaching Launch",
    )
    fig_dept_score.update_yaxes(
        range=[70, 100],
        title="Average Exam Score (%)",
    )
    add_month_axis(fig_dept_score)
    st.plotly_chart(
        apply_plotly_theme(fig_dept_score),
        width="stretch",
    )

    fig_dept_auth = go.Figure()
    fig_dept_auth.add_trace(
        go.Scatter(
            x=overview_trend["Month"],
            y=overview_trend["Active_Authority_Rate"] * 100,
            mode="lines+markers",
            name="Active Authority",
            line=dict(color=PERIWINKLE, width=3),
        )
    )
    fig_dept_auth.update_layout(
        title="Active authority rate by month",
        yaxis_title="Reviewers with active authority (%)",
    )
    fig_dept_auth.update_yaxes(range=[0, 100])
    add_month_axis(fig_dept_auth)
    st.plotly_chart(
        apply_plotly_theme(fig_dept_auth),
        width="stretch",
    )

    show_insight(
        "Basic Certification is permanent. Once a reviewer achieves their first "
        "monthly exam score of at least 90%, they remain certified. Authority is "
        "different and can be lost. The authority trend therefore tracks the "
        "reviewers who currently hold active authority."
    )

st.divider()

# ------------------------------------------------------------
# SECTION 02: SPECIALIST PERFORMANCE
# ------------------------------------------------------------

section_heading(
    "Specialist Performance",
    "Compare monthly results across enablement specialists. " + filter_note,
)

if selected_reviewers and not selected_specialists:
    st.info(
        "A reviewer filter is active without a specialist filter. "
        "The specialist comparison is limited to the selected reviewer's data."
    )

specialist_view = filtered_df.copy()

if not specialist_view.empty:
    specialist_monthly = (
        specialist_view.groupby(
            ["Enablement_Specialist", "Month_Number", "Month"],
            as_index=False,
        )
        .agg(
            Average_Exam_Score=("Monthly_Exam_Score_Percent", "mean"),
            Reviewer_Count=("Reviewer", "nunique"),
            Active_Authority_Rate=("Current_Authority_Active", "mean"),
        )
        .sort_values("Month_Number")
    )

    fig_specialist = px.line(
        specialist_monthly,
        x="Month",
        y="Average_Exam_Score",
        color="Enablement_Specialist",
        color_discrete_map=SPECIALIST_COLOURS,
        markers=True,
        title="Average monthly exam score by specialist",
    )
    fig_specialist.add_hline(
        y=90,
        line_dash="dash",
        line_color=AMBER,
        annotation_text="90% threshold",
    )
    fig_specialist.add_vline(
        x="July",
        line_dash="dot",
        line_color=GREEN,
        annotation_text="AI Coaching Launch",
    )
    fig_specialist.update_yaxes(
        range=[70, 100],
        title="Average Exam Score (%)",
    )
    add_month_axis(fig_specialist)
    st.plotly_chart(
        apply_plotly_theme(fig_specialist, height=440),
        width="stretch",
    )

    specialist_latest = (
        specialist_view.sort_values("Month_Number")
        .groupby("Enablement_Specialist", as_index=False)
        .tail(1)
    )

    specialist_annual = (
        specialist_view.groupby("Enablement_Specialist", as_index=False)
        .agg(
            Average_Exam_Score=("Monthly_Exam_Score_Percent", "mean"),
            Unique_Reviewers=("Reviewer", "nunique"),
            Active_Authority_Rate=("Current_Authority_Active", "mean"),
        )
        .sort_values("Average_Exam_Score", ascending=False)
    )

    col_sp1, col_sp2 = st.columns(2)

    with col_sp1:
        fig_sp_rank = px.bar(
            specialist_annual.sort_values("Average_Exam_Score"),
            x="Average_Exam_Score",
            y="Enablement_Specialist",
            orientation="h",
            color="Enablement_Specialist",
            color_discrete_map=SPECIALIST_COLOURS,
            title="Average exam score by specialist",
            text="Average_Exam_Score",
        )
        fig_sp_rank.update_traces(
            texttemplate="%{text:.1f}%",
            textposition="outside",
        )
        fig_sp_rank.update_xaxes(
            range=[0, 105],
            title="Average Exam Score (%)",
        )
        fig_sp_rank.update_yaxes(title="")
        st.plotly_chart(
            apply_plotly_theme(fig_sp_rank, height=390),
            width="stretch",
        )

    with col_sp2:
        fig_sp_count = px.bar(
            specialist_annual.sort_values("Unique_Reviewers"),
            x="Unique_Reviewers",
            y="Enablement_Specialist",
            orientation="h",
            color="Enablement_Specialist",
            color_discrete_map=SPECIALIST_COLOURS,
            title="Reviewers supported by specialist",
            text="Unique_Reviewers",
        )
        fig_sp_count.update_traces(textposition="outside")
        fig_sp_count.update_xaxes(title="Number of Reviewers")
        fig_sp_count.update_yaxes(title="")
        st.plotly_chart(
            apply_plotly_theme(fig_sp_count, height=390),
            width="stretch",
        )

    st.markdown("#### Specialist summary")
    specialist_display = specialist_annual.copy()
    specialist_display["Average_Exam_Score"] = specialist_display[
        "Average_Exam_Score"
    ].map(lambda x: format_percent(x))
    specialist_display["Active_Authority_Rate"] = specialist_display[
        "Active_Authority_Rate"
    ].map(lambda x: format_percent(x * 100))
    specialist_display = specialist_display.rename(
        columns={
            "Enablement_Specialist": "Enablement Specialist",
            "Average_Exam_Score": "Average Exam Score",
            "Unique_Reviewers": "Reviewers Supported",
            "Active_Authority_Rate": "Active Authority Rate",
        }
    )
    st.dataframe(
        specialist_display,
        hide_index=True,
        width="stretch",
    )
else:
    st.info("No specialist records match the selected filters.")

st.divider()

# ------------------------------------------------------------
# SECTION 03: POLICY GROUP PERFORMANCE
# ------------------------------------------------------------

section_heading(
    "Policy Group Performance",
    "Compare results across policy areas. " + filter_note,
)

policy_view = filtered_df.copy()

if not policy_view.empty:
    policy_monthly = (
        policy_view.groupby(
            ["Policy_Group", "Month_Number", "Month"],
            as_index=False,
        )
        .agg(
            Average_Exam_Score=("Monthly_Exam_Score_Percent", "mean"),
            Reviewer_Count=("Reviewer", "nunique"),
        )
        .sort_values("Month_Number")
    )

    fig_policy = px.line(
        policy_monthly,
        x="Month",
        y="Average_Exam_Score",
        color="Policy_Group",
        markers=True,
        title="Average monthly exam score by policy group",
    )
    fig_policy.add_hline(
        y=90,
        line_dash="dash",
        line_color=AMBER,
        annotation_text="90% threshold",
    )
    fig_policy.add_vline(
        x="July",
        line_dash="dot",
        line_color=GREEN,
        annotation_text="AI Coaching Launch",
    )
    fig_policy.update_yaxes(
        range=[70, 100],
        title="Average Exam Score (%)",
    )
    add_month_axis(fig_policy)
    st.plotly_chart(
        apply_plotly_theme(fig_policy, height=430),
        width="stretch",
    )

    policy_annual = (
        policy_view.groupby("Policy_Group", as_index=False)
        .agg(
            Average_Exam_Score=("Monthly_Exam_Score_Percent", "mean"),
            Unique_Reviewers=("Reviewer", "nunique"),
        )
        .sort_values("Average_Exam_Score", ascending=False)
    )

    fig_policy_rank = px.bar(
        policy_annual.sort_values("Average_Exam_Score"),
        x="Average_Exam_Score",
        y="Policy_Group",
        orientation="h",
        color="Average_Exam_Score",
        color_continuous_scale=["#D9D0F0", "#9184F5", "#4435F5"],
        title="Average exam score by policy group",
        text="Average_Exam_Score",
    )
    fig_policy_rank.update_traces(
        texttemplate="%{text:.1f}%",
        textposition="outside",
    )
    fig_policy_rank.update_xaxes(
        range=[0, 105],
        title="Average Exam Score (%)",
    )
    fig_policy_rank.update_yaxes(title="")
    st.plotly_chart(
        apply_plotly_theme(fig_policy_rank, height=390),
        width="stretch",
    )

    st.markdown("#### Policy group summary")
    policy_display = policy_annual.copy()
    policy_display["Average_Exam_Score"] = policy_display[
        "Average_Exam_Score"
    ].map(lambda x: format_percent(x))
    policy_display = policy_display.rename(
        columns={
            "Policy_Group": "Policy Group",
            "Average_Exam_Score": "Average Exam Score",
            "Unique_Reviewers": "Reviewers Supported",
        }
    )
    st.dataframe(
        policy_display,
        hide_index=True,
        width="stretch",
    )
else:
    st.info("No policy records match the selected filters.")

st.divider()

# ------------------------------------------------------------
# SECTION 04: INDIVIDUAL REVIEWER PROFILES
# ------------------------------------------------------------

section_heading(
    "Individual Reviewer Profiles",
    "Review an individual's monthly exam history, certification and authority status. "
    + filter_note,
)

reviewer_options = sorted(filtered_df["Reviewer"].dropna().unique().tolist())

if reviewer_options:
    profile_reviewer = st.selectbox(
        "Select a reviewer profile",
        reviewer_options,
    )

    reviewer_all = dashboard_df[
        dashboard_df["Reviewer"] == profile_reviewer
    ].sort_values("Month_Number").copy()

    reviewer_selected = filtered_df[
        filtered_df["Reviewer"] == profile_reviewer
    ].sort_values("Month_Number").copy()

    latest_profile = reviewer_all.iloc[-1]

    prof1, prof2, prof3, prof4 = st.columns(4)
    prof1.metric(
        "Average exam score",
        format_percent(safe_mean(reviewer_all["Monthly_Exam_Score_Percent"])),
    )
    prof2.metric(
        "Basic certification",
        latest_profile["Certification_Status"],
    )
    prof3.metric(
        "Current authority",
        "Active" if latest_profile["Current_Authority_Active"] else "Inactive",
    )
    prof4.metric(
        "Months monitored",
        f"{reviewer_all['Month'].nunique()}",
    )

    fig_profile = go.Figure()
    fig_profile.add_trace(
        go.Scatter(
            x=reviewer_all["Month"],
            y=reviewer_all["Monthly_Exam_Score_Percent"],
            mode="lines+markers",
            name="Monthly Exam Score",
            line=dict(color=PURPLE, width=3),
            marker=dict(size=8),
        )
    )
    fig_profile.add_hline(
        y=90,
        line_dash="dash",
        line_color=AMBER,
        annotation_text="90% authority retention threshold",
    )
    fig_profile.add_hline(
        y=95,
        line_dash="dot",
        line_color=GREEN,
        annotation_text="95% authority achievement threshold",
    )
    fig_profile.update_yaxes(
        range=[60, 100],
        title="Monthly Exam Score (%)",
    )
    add_month_axis(fig_profile)
    st.plotly_chart(
        apply_plotly_theme(fig_profile),
        width="stretch",
    )

    st.markdown("#### Monthly reviewer history")
    profile_history = reviewer_all[
        [
            "Month",
            "Monthly_Exam_Score_Percent",
            "Certification_Status",
            "Certification_Month",
            "Current_Authority_Active",
            "Authority_Status_Change",
            "Consecutive_Low_Scores",
            "PIP_Trigger",
        ]
    ].copy()

    profile_history = profile_history.rename(
        columns={
            "Month": "Month",
            "Monthly_Exam_Score_Percent": "Monthly Exam Score (%)",
            "Certification_Status": "Basic Certification",
            "Certification_Month": "Certification Achieved",
            "Current_Authority_Active": "Active Authority",
            "Authority_Status_Change": "Authority Status Change",
            "Consecutive_Low_Scores": "Consecutive Scores Below 90%",
            "PIP_Trigger": "PIP Triggered",
        }
    )
    profile_history["Monthly Exam Score (%)"] = profile_history[
        "Monthly Exam Score (%)"
    ].map(lambda x: format_percent(x))
    profile_history["Active Authority"] = profile_history[
        "Active Authority"
    ].map(lambda x: "Active" if x else "Inactive")
    profile_history["PIP Triggered"] = profile_history[
        "PIP Triggered"
    ].map(lambda x: "Yes" if x else "No")
    st.dataframe(
        profile_history,
        hide_index=True,
        width="stretch",
    )

    reviewer_pips = filtered_pip_df[
        filtered_pip_df["Reviewer"] == profile_reviewer
    ].copy()

    st.markdown("#### PIP history")
    if reviewer_pips.empty:
        st.info("No PIP records are available for this reviewer in the selected period.")
    else:
        pip_columns = [
            column for column in [
                "PIP_ID",
                "PIP_Start_Month",
                "Total_Assessment_Attempts",
                "First_Assessment_Score",
                "Final_Assessment_Score",
                "PIP_Status",
                "Authority_Outcome",
                "Repeat_PIP",
            ]
            if column in reviewer_pips.columns
        ]
        st.dataframe(
            reviewer_pips[pip_columns],
            hide_index=True,
            width="stretch",
        )

        reviewer_weekly = filtered_weekly_pip_df[
            filtered_weekly_pip_df["Reviewer"] == profile_reviewer
        ].copy()

        if not reviewer_weekly.empty:
            st.markdown("#### Weekly PIP assessments")
            weekly_columns = [
                column for column in [
                    "PIP_ID",
                    "Assessment_Week",
                    "Attempt_Number",
                    "Assessment_Score_Percent",
                    "Assessment_Outcome",
                    "PIP_Final_Status",
                ]
                if column in reviewer_weekly.columns
            ]
            st.dataframe(
                reviewer_weekly[weekly_columns],
                hide_index=True,
                width="stretch",
            )
else:
    st.info("No reviewer profiles match the selected filters.")

st.divider()

# ------------------------------------------------------------
# SECTION 05: BASIC CERTIFICATION AND AUTHORITY
# ------------------------------------------------------------

section_heading(
    "Basic Certification and Authority",
    "Basic Certification is permanent after the first monthly exam score of at least 90%. "
    "Authority is separate and can be lost or regained. " + filter_note,
)

cert_source = filtered_df.copy()

if not cert_source.empty:
    new_certifications = (
        cert_source.groupby(["Month_Number", "Month"], as_index=False)
        .agg(
            New_Certifications=("_New_Certification", "sum"),
        )
        .sort_values("Month_Number")
    )

    first_cert_month = (
        dashboard_df[dashboard_df["_New_Certification"]]
        .groupby("Reviewer")["Month_Number"]
        .min()
    )

    selected_reviewer_count = cert_source["Reviewer"].nunique()
    cumulative_certifications = []
    for month_number in sorted(cert_source["Month_Number"].dropna().unique()):
        cumulative_certifications.append(
            {
                "Month_Number": month_number,
                "Month": MONTH_ORDER[int(month_number) - 1],
                "Cumulative_Certified": int(
                    first_cert_month[
                        first_cert_month.index.isin(cert_source["Reviewer"].unique())
                    ].le(month_number).sum()
                ),
            }
        )

    cumulative_cert_df = pd.DataFrame(cumulative_certifications)

    cert_col1, cert_col2 = st.columns(2)

    with cert_col1:
        fig_new_cert = px.bar(
            new_certifications,
            x="Month",
            y="New_Certifications",
            title="New Basic Certifications achieved each month",
            text="New_Certifications",
            color_discrete_sequence=[PERIWINKLE],
        )
        fig_new_cert.update_traces(textposition="outside")
        fig_new_cert.update_yaxes(title="Number of new certifications")
        add_month_axis(fig_new_cert)
        st.plotly_chart(
            apply_plotly_theme(fig_new_cert),
            width="stretch",
        )

    with cert_col2:
        fig_cumulative_cert = px.line(
            cumulative_cert_df,
            x="Month",
            y="Cumulative_Certified",
            markers=True,
            title="Cumulative number of certified reviewers",
        )
        fig_cumulative_cert.update_traces(
            line=dict(color=PURPLE, width=3),
            marker=dict(size=8),
        )
        fig_cumulative_cert.update_yaxes(
            title="Number of certified reviewers",
            rangemode="tozero",
        )
        add_month_axis(fig_cumulative_cert)
        st.plotly_chart(
            apply_plotly_theme(fig_cumulative_cert),
            width="stretch",
        )

    authority_monthly = (
        cert_source.groupby(["Month_Number", "Month"], as_index=False)
        .agg(
            Active_Authority_Rate=("Current_Authority_Active", "mean"),
            Active_Authority_Count=("Current_Authority_Active", "sum"),
            Reviewer_Count=("Reviewer", "nunique"),
        )
        .sort_values("Month_Number")
    )

    fig_authority = px.line(
        authority_monthly,
        x="Month",
        y="Active_Authority_Rate",
        markers=True,
        title="Monthly active authority rate",
    )
    fig_authority.update_traces(
        line=dict(color=GREEN, width=3),
        marker=dict(size=8),
    )
    fig_authority.update_yaxes(
        tickformat=".0%",
        range=[0, 1],
        title="Reviewers with active authority (%)",
    )
    add_month_axis(fig_authority)
    st.plotly_chart(
        apply_plotly_theme(fig_authority),
        width="stretch",
    )

    show_insight(
        "Certification is achieved once, on the first monthly exam score of at least 90%. "
        "A later score below 90% does not remove Basic Certification. Initial authority "
        "requires a score of at least 95% after certification. Once authority is active, "
        "a monthly score of at least 90% retains it. A score below 90% removes authority. "
        "After authority is lost, a subsequent score of at least 95% is required to regain it."
    )
else:
    st.info("No certification or authority records match the selected filters.")

st.divider()

# ------------------------------------------------------------
# SECTION 06: REVIEWER MANAGEMENT ATTENTION
# ------------------------------------------------------------

section_heading(
    "Reviewer Management Attention",
    "Identify reviewers who may need follow-up based on their latest monthly result, "
    "current authority and the latest PIP assessment outcome. " + filter_note,
)

management_source = filtered_df.sort_values(
    ["Reviewer", "Month_Number"]
).copy()

if not management_source.empty:
    latest_management = management_source.groupby(
        "Reviewer", as_index=False
    ).tail(1).copy()

    latest_management["Management_Flag"] = np.select(
        [
            latest_management["Monthly_Exam_Score_Percent"] < 90,
            ~latest_management["Current_Authority_Active"],
        ],
        [
            "Latest monthly score below 90%",
            "Authority inactive",
        ],
        default="No current flag",
    )

    # For each PIP, use the latest recorded assessment attempt.
    latest_pip_attempt = (
        filtered_weekly_pip_df.sort_values(
            ["PIP_ID", "Attempt_Number", "Assessment_Week"]
        )
        .groupby("PIP_ID", as_index=False)
        .tail(1)
        .copy()
    )

    unsuccessful_latest_pips = latest_pip_attempt[
        latest_pip_attempt["Assessment_Outcome"] == "Unsuccessful"
    ]["PIP_ID"].unique()

    latest_management["Latest_PIP_Assessment_Unsuccessful"] = (
        latest_management["PIP_ID"].isin(unsuccessful_latest_pips)
    )

    latest_management.loc[
        latest_management["Latest_PIP_Assessment_Unsuccessful"],
        "Management_Flag",
    ] = "Latest recorded PIP assessment unsuccessful"

    management_display = latest_management[
        [
            "Reviewer",
            "Enablement_Specialist",
            "Policy_Group",
            "Month",
            "Monthly_Exam_Score_Percent",
            "Certification_Status",
            "Current_Authority_Active",
            "Consecutive_Low_Scores",
            "PIP_ID",
            "Management_Flag",
        ]
    ].copy()

    management_display = management_display.rename(
        columns={
            "Reviewer": "Reviewer",
            "Enablement_Specialist": "Enablement Specialist",
            "Policy_Group": "Policy Group",
            "Month": "Latest Month",
            "Monthly_Exam_Score_Percent": "Latest Exam Score (%)",
            "Certification_Status": "Basic Certification",
            "Current_Authority_Active": "Active Authority",
            "Consecutive_Low_Scores": "Consecutive Scores Below 90%",
            "PIP_ID": "PIP ID",
            "Management_Flag": "Management Flag",
        }
    )
    management_display["Latest Exam Score (%)"] = management_display[
        "Latest Exam Score (%)"
    ].map(lambda x: format_percent(x))
    management_display["Active Authority"] = management_display[
        "Active Authority"
    ].map(lambda x: "Active" if x else "Inactive")

    st.dataframe(
        management_display.sort_values(
            ["Management Flag", "Latest Exam Score (%)"]
        ),
        hide_index=True,
        width="stretch",
    )

    flag_counts = (
        latest_management["Management_Flag"]
        .value_counts()
        .rename_axis("Management Flag")
        .reset_index(name="Reviewers")
    )
    st.markdown("#### Management flag summary")
    st.dataframe(
        flag_counts,
        hide_index=True,
        width="stretch",
    )
else:
    st.info("No reviewer records match the selected filters.")

st.divider()

# ------------------------------------------------------------
# SECTION 07: PIP ANALYSIS
# ------------------------------------------------------------

section_heading(
    "Performance Improvement Plan (PIP) Analysis",
    "Explore PIP outcomes, repeat PIPs and weekly assessment performance. "
    + filter_note,
)

if not filtered_pip_df.empty:
    pip_total = filtered_pip_df["PIP_ID"].nunique()
    pip_success = (
        filtered_pip_df["PIP_Status"].astype(str).str.lower().str.contains("success").sum()
    )
    pip_failed = (
        filtered_pip_df["PIP_Status"].astype(str).str.lower().str.contains("fail").sum()
    )
    repeat_pips = filtered_pip_df["Repeat_PIP"].sum()

    pip1, pip2, pip3, pip4 = st.columns(4)
    pip1.metric("PIPs", f"{pip_total:,}")
    pip2.metric("Successful PIPs", f"{int(pip_success):,}")
    pip3.metric("Failed PIPs", f"{int(pip_failed):,}")
    pip4.metric("Repeat PIPs", f"{int(repeat_pips):,}")

    pip_col1, pip_col2 = st.columns(2)

    with pip_col1:
        pip_status_counts = (
            filtered_pip_df["PIP_Status"]
            .fillna("Not recorded")
            .value_counts()
            .rename_axis("PIP Status")
            .reset_index(name="PIPs")
        )
        fig_pip_status = px.pie(
            pip_status_counts,
            names="PIP Status",
            values="PIPs",
            hole=0.55,
            title="PIP outcomes",
            color_discrete_sequence=[GREEN, RED, PERIWINKLE, PEACH],
        )
        st.plotly_chart(
            apply_plotly_theme(fig_pip_status),
            width="stretch",
        )

    with pip_col2:
        repeat_counts = (
            filtered_pip_df["Repeat_PIP"]
            .map({True: "Repeat PIP", False: "First PIP"})
            .value_counts()
            .rename_axis("PIP Type")
            .reset_index(name="PIPs")
        )
        fig_repeat = px.bar(
            repeat_counts,
            x="PIP Type",
            y="PIPs",
            color="PIP Type",
            color_discrete_map={
                "First PIP": PERIWINKLE,
                "Repeat PIP": PEACH,
            },
            title="First versus repeat PIPs",
            text="PIPs",
        )
        fig_repeat.update_traces(textposition="outside")
        st.plotly_chart(
            apply_plotly_theme(fig_repeat),
            width="stretch",
        )

    st.markdown("#### PIP records")
    pip_display_columns = [
        column for column in [
            "PIP_ID",
            "Reviewer",
            "Enablement_Specialist",
            "Policy_Group",
            "PIP_Start_Month",
            "Total_Assessment_Attempts",
            "First_Assessment_Score",
            "Final_Assessment_Score",
            "Successful_Assessment_Count",
            "PIP_Status",
            "Authority_Outcome",
            "Repeat_PIP",
        ]
        if column in filtered_pip_df.columns
    ]
    st.dataframe(
        filtered_pip_df[pip_display_columns],
        hide_index=True,
        width="stretch",
    )

    if not filtered_weekly_pip_df.empty:
        st.markdown("#### Weekly PIP assessment attempts")

        weekly_attempt_summary = (
            filtered_weekly_pip_df.groupby("Attempt_Number", as_index=False)
            .agg(
                Average_Assessment_Score=("Assessment_Score_Percent", "mean"),
                Assessment_Count=("PIP_ID", "count"),
            )
            .sort_values("Attempt_Number")
        )

        fig_weekly_attempts = px.bar(
            weekly_attempt_summary,
            x="Attempt_Number",
            y="Average_Assessment_Score",
            text="Average_Assessment_Score",
            title="Average score by PIP assessment attempt",
            color_discrete_sequence=[PERIWINKLE],
        )
        fig_weekly_attempts.update_traces(
            texttemplate="%{text:.1f}%",
            textposition="outside",
        )
        fig_weekly_attempts.add_hline(
            y=95,
            line_dash="dash",
            line_color=GREEN,
            annotation_text="PIP pass threshold: above 95%",
        )
        fig_weekly_attempts.update_yaxes(
            range=[0, 110],
            title="Average Assessment Score (%)",
        )
        st.plotly_chart(
            apply_plotly_theme(fig_weekly_attempts),
            width="stretch",
        )

        st.dataframe(
            filtered_weekly_pip_df[
                [
                    "PIP_ID",
                    "Reviewer",
                    "Assessment_Week",
                    "Attempt_Number",
                    "Assessment_Score_Percent",
                    "Assessment_Outcome",
                    "PIP_Final_Status",
                ]
            ],
            hide_index=True,
            width="stretch",
        )
else:
    st.info("No PIP records match the selected filters.")

st.divider()

# ------------------------------------------------------------
# SECTION 08: DATA EXPLORATION
# ------------------------------------------------------------

section_heading(
    "Data Exploration",
    "Explore the underlying monthly reviewer records and the available variables. "
    + filter_note,
)

explore_tab1, explore_tab2, explore_tab3 = st.tabs(
    ["Monthly Records", "Reviewer Summary", "Data Dictionary"]
)

with explore_tab1:
    st.markdown("#### Monthly reviewer records")
    explore_columns = [
        column for column in [
            "Year",
            "Month",
            "Reviewer",
            "Enablement_Specialist",
            "Policy_Group",
            "Monthly_Exam_Score_Percent",
            "AI_Coaching_Active",
            "Certification_Status",
            "Certification_Month",
            "Initial_Authority_Achieved",
            "Current_Authority_Active",
            "Consecutive_Low_Scores",
            "PIP_Trigger",
            "PIP_ID",
            "Authority_Status_Change",
        ]
        if column in filtered_df.columns
    ]
    explore_display = filtered_df[explore_columns].copy()
    if "Monthly_Exam_Score_Percent" in explore_display.columns:
        explore_display["Monthly_Exam_Score_Percent"] = explore_display[
            "Monthly_Exam_Score_Percent"
        ].map(lambda x: format_percent(x))
    st.dataframe(
        explore_display,
        hide_index=True,
        width="stretch",
    )

with explore_tab2:
    st.markdown("#### Reviewer-level summary")
    st.dataframe(
        reviewer_summary,
        hide_index=True,
        width="stretch",
    )

with explore_tab3:
    if "Data Dictionary" in workbook:
        dictionary_df = workbook["Data Dictionary"].copy()
        st.dataframe(
            dictionary_df,
            hide_index=True,
            width="stretch",
        )
    else:
        st.info("The workbook does not contain a Data Dictionary worksheet.")

st.divider()

# ------------------------------------------------------------
# SECTION 09: APPLIED STATISTICAL FINDINGS
# ------------------------------------------------------------

section_heading(
    "Applied Statistical Findings",
    "Interpret the statistical tests used to investigate performance patterns "
    "in the 2026 synthetic dataset. " + filter_note,
)

st.markdown("### Paired before-and-after comparison")

st.markdown(
    """
    **What are we trying to find out?**

    Did reviewers' average monthly exam scores change between the first and
    second halves of 2026?

    **Why are we comparing these results?**

    We compare each reviewer's average score from January to June with the
    same reviewer's average score from July to December. This paired approach
    accounts for the fact that the two sets of scores come from the same
    reviewers.

    **What did we find?**
    """
)

paired_result = VALIDATED_STATISTICS[0]
st.metric(
    "Mean change in exam score",
    paired_result["Result"].replace("Mean change: ", ""),
)
st.write(paired_result["Statistic"])
show_insight(paired_result["Interpretation"])

st.divider()

st.markdown("### Kruskal-Wallis test")

st.markdown(
    """
    **What are we trying to find out?**

    Do average exam scores differ across the seven enablement specialist groups?

    **Why are we comparing these results?**

    The Kruskal-Wallis test compares the score distributions across more than
    two independent groups. It is a non-parametric alternative to a one-way
    ANOVA and does not require normally distributed scores.
    """
)

kw_result = VALIDATED_STATISTICS[1]
st.write(f"**Test statistic:** {kw_result['Result']}")
st.write(f"**P-value:** {kw_result['Statistic']}")
show_insight(kw_result["Interpretation"])

st.divider()

st.markdown("### Spearman rank correlation")

st.markdown(
    """
    **What are we trying to find out?**

    Do reviewers who have been monitored for longer tend to achieve higher
    or lower average exam scores than reviewers with shorter monitoring histories?

    **Why are we comparing these results?**

    We compare the number of months each reviewer was monitored in the 2026
    dataset with their average monthly exam score. This helps us understand
    whether longer monitoring history is associated with better or worse
    performance. Monitoring duration here refers to the number of observed
    months in this dataset. It does not represent a confirmed employment
    start date, job grade or formal seniority level.
    """
)

spearman_result = VALIDATED_STATISTICS[2]
st.write(f"**Spearman correlation:** {spearman_result['Result']}")
st.write(f"**P-value:** {spearman_result['Statistic']}")
show_insight(spearman_result["Interpretation"])

st.divider()

st.markdown("### Mann-Whitney U test")

st.markdown(
    """
    **What are we trying to find out?**

    Do reviewers who already held authority before the analysis period have
    different average exam scores from reviewers who did not?

    **Why are we comparing these results?**

    The Mann-Whitney U test compares the score distributions of two independent
    groups. It is a non-parametric alternative to the independent-samples
    t-test and is suitable when the assumptions for a parametric comparison
    are not met.
    """
)

mw_result = VALIDATED_STATISTICS[3]
st.write(f"**P-value:** {mw_result['Statistic']}")
show_insight(mw_result["Interpretation"])

with st.expander("Authority cohort performance comparison"):
    if not reviewer_summary.empty:
        cohort_source = reviewer_summary.copy()
        cohort_source["Authority Cohort"] = np.where(
            cohort_source["Pre_Existing_Authority"],
            "Pre-existing authority",
            "No pre-existing authority",
        )

        cohort_summary = (
            cohort_source.groupby("Authority Cohort", as_index=False)
            .agg(
                Reviewers=("Reviewer", "nunique"),
                Average_Exam_Score=("Mean_Score", "mean"),
                Median_Exam_Score=("Mean_Score", "median"),
            )
        )
        cohort_summary["Average_Exam_Score"] = cohort_summary[
            "Average_Exam_Score"
        ].map(lambda x: format_percent(x))
        cohort_summary["Median_Exam_Score"] = cohort_summary[
            "Median_Exam_Score"
        ].map(lambda x: format_percent(x))
        cohort_summary = cohort_summary.rename(
            columns={
                "Authority Cohort": "Authority Cohort",
                "Reviewers": "Reviewers",
                "Average_Exam_Score": "Average Exam Score",
                "Median_Exam_Score": "Median Exam Score",
            }
        )
        st.dataframe(
            cohort_summary,
            hide_index=True,
            width="stretch",
        )
    else:
        st.info("No reviewer cohort data is available for the selected filters.")

st.divider()

st.markdown("### Statistical findings summary")

summary_df = pd.DataFrame(
    [
        {
            "Analysis": item["Analysis"],
            "Result": item["Result"],
            "Statistic": item["Statistic"],
            "Interpretation": item["Interpretation"],
        }
        for item in VALIDATED_STATISTICS
    ]
)

st.dataframe(
    summary_df,
    hide_index=True,
    width="stretch",
)

st.caption(
    "The statistical results shown above are the validated results from the "
    "applied-statistics analysis. Interactive dashboard filters change the "
    "descriptive views, not these pre-calculated test results."
)

st.divider()

# ------------------------------------------------------------
# FOOTER
# ------------------------------------------------------------

st.caption(
    "2026 Training Effectiveness Dashboard | Synthetic data | "
    "Certification, authority and PIP rules are calculated from the monthly "
    "reviewer history. The original Excel workbook remains unchanged."
)
