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

        missing = [
            column for column in required
            if column not in workbook[sheet_name].columns
        ]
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


# ------------------------------------------------------------
# MONTHLY DATA PREPARATION
# ------------------------------------------------------------

dashboard_df["Year"] = pd.to_numeric(
    dashboard_df["Year"], errors="coerce"
)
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

if "AI_Coaching_Active" not in dashboard_df.columns:
    dashboard_df["AI_Coaching_Active"] = False

if "PIP_ID" not in dashboard_df.columns:
    dashboard_df["PIP_ID"] = np.nan

dashboard_df["Specialist_Source_ID"] = dashboard_df["Enablement_Specialist"]
dashboard_df["Policy_Source_ID"] = dashboard_df["Policy_Group"]

dashboard_df["Enablement_Specialist"] = (
    dashboard_df["Enablement_Specialist"].replace(SPECIALIST_NAMES)
)
dashboard_df["Policy_Group"] = (
    dashboard_df["Policy_Group"].replace(POLICY_NAMES)
)
dashboard_df["_AI_Coaching"] = dashboard_df["AI_Coaching_Active"].map(to_bool)


# ------------------------------------------------------------
# LIVE QUEUE ACCURACY AND AUTHORITY CALCULATIONS
# ------------------------------------------------------------

# The first monthly exam score of 90% or above establishes the
# permanent Live Queue Accuracy achievement milestone.
#
# Subsequent monthly scores represent ongoing Live Queue Accuracy.
#
# Authority rules:
# - Initial authority requires 95% or above after the milestone.
# - Active authority is retained at 90% or above.
# - A score below 90% immediately removes authority.
# - After authority is lost, 95% or above is required to regain it.
# - Two consecutive monthly scores below 90% trigger a PIP.
# - PIP assessments do not automatically restore authority.


def calculate_reviewer_states(group):
    group = group.sort_values(
        ["Year", "Month_Number"]
    ).copy()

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

        gained_authority = False
        initial_authority_event = False
        lost_authority = False
        new_certification = False

        if pd.notna(score):

            if score < 90:
                consecutive_low += 1
            else:
                consecutive_low = 0

            # First score of at least 90% establishes the milestone.
            if not certified and score >= 90:
                certified = True
                certification_month = month
                certification_attempts = len(certification_status) + 1
                new_certification = True

            # Authority is separate from the Live Queue Accuracy milestone.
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

        elif (
            gained_authority
            and ever_authority_values
            and ever_authority_values[-1]
        ):
            change = "Authority Regained Through Monthly Exam"

        elif gained_authority:
            change = "Initial Authority Achieved"

        elif authority_active:
            change = "Authority Retained"

        else:
            change = "No Active Authority"

        certification_status.append(
            "Achieved" if certified else "Not Yet Achieved"
        )
        certification_months.append(
            certification_month or "Not recorded"
        )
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


# Explicit reviewer loop preserves the Reviewer column across Pandas versions.

reviewer_groups = []

for reviewer, reviewer_data in dashboard_df.groupby(
    "Reviewer", sort=False
):
    reviewer_data = reviewer_data.copy()
    reviewer_data["Reviewer"] = reviewer
    reviewer_groups.append(
        calculate_reviewer_states(reviewer_data)
    )

if reviewer_groups:
    dashboard_df = pd.concat(
        reviewer_groups,
        ignore_index=True,
    )
else:
    dashboard_df = dashboard_df.copy()

dashboard_df = dashboard_df.sort_values(
    ["Year", "Month_Number", "Reviewer"]
).reset_index(drop=True)


# ------------------------------------------------------------
# PIP DATA PREPARATION
# ------------------------------------------------------------

pip_df = workbook["PIP Analysis"].copy()
weekly_pip_df = workbook["Weekly PIP Assessments"].copy()

for frame in [pip_df, weekly_pip_df]:
    frame["Enablement_Specialist"] = (
        frame["Enablement_Specialist"].replace(SPECIALIST_NAMES)
    )
    frame["Policy_Group"] = (
        frame["Policy_Group"].replace(POLICY_NAMES)
    )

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
        pip_df[column] = pd.to_numeric(
            pip_df[column], errors="coerce"
        )

weekly_pip_df["Attempt_Number"] = pd.to_numeric(
    weekly_pip_df["Attempt_Number"], errors="coerce"
)

weekly_pip_df["Assessment_Score_Percent"] = pd.to_numeric(
    weekly_pip_df["Assessment_Score_Percent"], errors="coerce"
)

# PIP pass rule:
# - Score must be strictly above 95%.
# - Exactly 95% is unsuccessful.
# - Maximum of three attempts.

weekly_pip_df = weekly_pip_df.sort_values(
    ["PIP_ID", "Attempt_Number"]
).copy()

weekly_pip_df["Within_Three_Attempts"] = (
    weekly_pip_df["Attempt_Number"] <= 3
)

weekly_pip_df["Assessment_Outcome"] = np.where(
    weekly_pip_df["Within_Three_Attempts"]
    & (weekly_pip_df["Assessment_Score_Percent"] > 95),
    "Successful",
    "Unsuccessful",
)

weekly_pip_df.loc[
    ~weekly_pip_df["Within_Three_Attempts"],
    "Assessment_Outcome",
] = "Excluded: beyond three attempts"

weekly_pip_df["PIP_Final_Status"] = "Pending"

pip_attempt_summary = (
    weekly_pip_df[
        weekly_pip_df["Within_Three_Attempts"]
    ]
    .groupby("PIP_ID", as_index=False)
    .agg(
        Calculated_Attempts=("Attempt_Number", "count"),
        Calculated_First_Score=("Assessment_Score_Percent", "first"),
        Calculated_Final_Score=("Assessment_Score_Percent", "last"),
        Calculated_Successes=(
            "Assessment_Outcome",
            lambda x: x.eq("Successful").sum(),
        ),
        Calculated_Passed=(
            "Assessment_Outcome",
            lambda x: x.eq("Successful").any(),
        ),
    )
)

pip_attempt_summary["Calculated_PIP_Status"] = np.select(
    [
        pip_attempt_summary["Calculated_Passed"],
        pip_attempt_summary["Calculated_Attempts"] >= 3,
    ],
    ["Successful", "Failed"],
    default="Pending",
)

pip_df = pip_df.drop(
    columns=[
        "Total_Assessment_Attempts",
        "First_Assessment_Score",
        "Final_Assessment_Score",
        "Successful_Assessment_Count",
        "PIP_Status",
    ],
    errors="ignore",
).merge(
    pip_attempt_summary,
    on="PIP_ID",
    how="left",
)

pip_df["Total_Assessment_Attempts"] = (
    pip_df["Calculated_Attempts"].fillna(0).astype(int)
)

pip_df["First_Assessment_Score"] = (
    pip_df["Calculated_First_Score"]
)

pip_df["Final_Assessment_Score"] = (
    pip_df["Calculated_Final_Score"]
)

pip_df["Successful_Assessment_Count"] = (
    pip_df["Calculated_Successes"].fillna(0).astype(int)
)

pip_df["PIP_Status"] = (
    pip_df["Calculated_PIP_Status"].fillna("Pending")
)

pip_df["Authority_Outcome"] = np.where(
    pip_df["PIP_Status"].eq("Successful"),
    "Authority not automatically restored. Monthly exam score of 95% or above required.",
    np.where(
        pip_df["PIP_Status"].eq("Failed"),
        "Authority already lost following monthly score below 90%.",
        "Authority remains inactive while PIP is pending.",
    ),
)

weekly_pip_df["PIP_Final_Status"] = weekly_pip_df["PIP_ID"].map(
    pip_df.set_index("PIP_ID")["PIP_Status"]
)

pip_status_lookup = pip_df.set_index("PIP_ID")["PIP_Status"]

dashboard_df["PIP_Calculated_Status"] = (
    dashboard_df["PIP_ID"].map(pip_status_lookup)
)

dashboard_df["PIP_Pending"] = (
    dashboard_df["PIP_Calculated_Status"].eq("Pending")
)

dashboard_df["_PIP_Pending"] = dashboard_df["PIP_Pending"]


# ------------------------------------------------------------
# REUSABLE HELPERS
# ------------------------------------------------------------

def latest_per_reviewer(data):
    if data.empty:
        return data.copy()

    return (
        data.sort_values(["Month_Number"])
        .drop_duplicates("Reviewer", keep="last")
        .copy()
    )


def safe_rate(numerator, denominator):
    if denominator in (0, None) or pd.isna(denominator):
        return 0.0

    return float(numerator) / float(denominator) * 100


def pct(value):
    return "N/A" if pd.isna(value) else f"{value:.2f}%"


def score_change_text(current, previous):
    if pd.isna(current) or pd.isna(previous):
        return "A previous-month comparison is not available."

    difference = current - previous

    if difference > 0:
        return f"The average score increased by {difference:.2f} percentage points."

    if difference < 0:
        return f"The average score decreased by {abs(difference):.2f} percentage points."

    return "The average score was unchanged from the previous month."


def add_commentary(title, observations):
    lines = "".join(
        f"<li>{item}</li>"
        for item in observations
        if item
    )

    if lines:
        st.markdown(
            f'<div class="insight-box"><strong>{title}</strong><ul>{lines}</ul></div>',
            unsafe_allow_html=True,
        )


def chart_layout(fig, height=390):
    fig.update_layout(
        height=height,
        paper_bgcolor="rgba(255,255,255,0.0)",
        plot_bgcolor="rgba(255,255,255,0.0)",
        font=dict(color=DARK),
        margin=dict(l=20, r=20, t=55, b=20),
        legend_title_text="",
    )
    return fig


def filter_pip_data(
    pip_data,
    selected_specialist,
    selected_policy,
    selected_reviewer,
    selected_month,
):
    result = pip_data.copy()

    if selected_specialist != "All Specialists":
        result = result[
            result["Enablement_Specialist"] == selected_specialist
        ]

    if selected_policy != "All Policy Groups":
        result = result[
            result["Policy_Group"] == selected_policy
        ]

    if selected_reviewer != "All Reviewers":
        result = result[
            result["Reviewer"] == selected_reviewer
        ]

    if selected_month != "All Months":
        result = result[
            result["PIP_Start_Month"] == selected_month
        ]

    return result


def dynamic_commentary(
    data,
    section_name,
    selected_month,
    comparison_data=None,
):
    """Comment on the selected period and compare with the prior month."""
    if data.empty:
        add_commentary(
            f"{section_name}: no matching records",
            [
                "No records match the current filter combination. "
                "Change or clear a filter to view results."
            ],
        )
        return

    comparison_data = (
        data if comparison_data is None else comparison_data
    )

    focus_data = (
        data[data["Month"] == selected_month].copy()
        if selected_month != "All Months" and "Month" in data.columns
        else data.copy()
    )

    if focus_data.empty:
        add_commentary(
            f"{section_name}: no matching records",
            [
                "No records match the selected month and organisational filters."
            ],
        )
        return

    average = focus_data["Monthly_Exam_Score_Percent"].mean()
    reviewers = focus_data["Reviewer"].nunique()

    observations = [
        f"The selected data contains {len(focus_data):,} reviewer-month records across {reviewers} unique reviewers.",
        f"The average monthly examination score is {average:.2f}%.",
    ]

    if selected_month != "All Months":
        month_number = MONTH_ORDER.index(selected_month) + 1
        previous_month = (
            MONTH_ORDER[month_number - 2]
            if month_number > 1
            else None
        )

        if previous_month:
            previous_data = comparison_data[
                comparison_data["Month"] == previous_month
            ]

            if not previous_data.empty:
                previous_average = previous_data[
                    "Monthly_Exam_Score_Percent"
                ].mean()

                observations.append(
                    score_change_text(average, previous_average)
                )
            else:
                observations.append(
                    f"A direct comparison with {previous_month} is unavailable for this filter combination."
                )
        else:
            observations.append(
                "January is the first reporting month, so there is no previous month for comparison."
            )

    below_90 = int(
        (focus_data["Monthly_Exam_Score_Percent"] < 90).sum()
    )

    observations.append(
        f"{below_90} of {len(focus_data)} monthly records have an examination score below 90%."
    )

    add_commentary(
        f"{section_name}: selected-filter observations",
        observations,
    )


def render_empty(message):
    st.info(message)


# ------------------------------------------------------------
# DASHBOARD HEADING
# ------------------------------------------------------------

st.title("2026 Training Effectiveness Dashboard")

st.caption(
    "Department performance, specialist effectiveness, reviewer development "
    "and training outcomes"
)

st.markdown(
    '<p class="section-note">Management reporting | 2026 synthetic training dataset</p>',
    unsafe_allow_html=True,
)


# ------------------------------------------------------------
# DATASET SNAPSHOT
# ------------------------------------------------------------

annual_overview = workbook["Annual Overview"].copy()
annual_row = annual_overview.iloc[0]

top1, top2, top3, top4 = st.columns(4)

top1.metric(
    "Reviewer-month records",
    f"{len(dashboard_df):,}",
)

top2.metric(
    "Unique reviewers",
    f"{dashboard_df['Reviewer'].nunique():,}",
)

top3.metric(
    "Enablement Specialists",
    f"{dashboard_df['Enablement_Specialist'].nunique():,}",
)

top4.metric(
    "PIP cases",
    f"{pip_df['PIP_ID'].nunique():,}",
)

with st.expander("Dataset and source information"):
    st.write(
        "The dashboard loads the Excel workbook from the repository's data folder. "
        "The twelve monthly worksheets provide reviewer-level records. The PIP Analysis "
        "and Weekly PIP Assessments worksheets provide separate PIP case and assessment "
        "detail. Summary worksheets are retained for validation and reference."
    )

    st.write(
        f"Monthly reviewer records: {len(dashboard_df):,} | "
        f"PIP cases: {pip_df['PIP_ID'].nunique():,} | "
        f"Weekly assessment records: {len(weekly_pip_df):,}"
    )


# ------------------------------------------------------------
# GLOBAL FILTERS
# ------------------------------------------------------------

st.divider()
st.header("Dashboard Filters")

with st.sidebar:
    st.title("Dashboard Filters")

    years = sorted(
        dashboard_df["Year"].dropna().astype(int).unique().tolist()
    )

    selected_year = st.selectbox(
        "Year",
        years,
        index=0,
    )

    month_options = ["All Months"] + [
        month for month in MONTH_ORDER
        if month in dashboard_df["Month"].dropna().unique().tolist()
    ]

    selected_month = st.selectbox(
        "Month",
        month_options,
    )

    specialist_options = ["All Specialists"] + sorted(
        dashboard_df["Enablement_Specialist"].dropna().unique().tolist()
    )

    selected_specialist = st.selectbox(
        "Enablement Specialist",
        specialist_options,
    )

    policy_options = ["All Policy Groups"] + sorted(
        dashboard_df["Policy_Group"].dropna().unique().tolist()
    )

    selected_policy = st.selectbox(
        "Policy Group",
        policy_options,
    )

    reviewer_options = ["All Reviewers"] + sorted(
        dashboard_df["Reviewer"].dropna().unique().tolist()
    )

    selected_reviewer = st.selectbox(
        "Reviewer",
        reviewer_options,
    )


# Apply filters to reviewer-month records.
filtered_df = dashboard_df[
    dashboard_df["Year"] == selected_year
].copy()

if selected_specialist != "All Specialists":
    filtered_df = filtered_df[
        filtered_df["Enablement_Specialist"] == selected_specialist
    ]

if selected_policy != "All Policy Groups":
    filtered_df = filtered_df[
        filtered_df["Policy_Group"] == selected_policy
    ]

if selected_reviewer != "All Reviewers":
    filtered_df = filtered_df[
        filtered_df["Reviewer"] == selected_reviewer
    ]

if selected_month != "All Months":
    filtered_df = filtered_df[
        filtered_df["Month"] == selected_month
    ]


# Keep an all-month filtered population for trend and previous-month comparisons.
period_df = dashboard_df[
    dashboard_df["Year"] == selected_year
].copy()

if selected_specialist != "All Specialists":
    period_df = period_df[
        period_df["Enablement_Specialist"] == selected_specialist
    ]

if selected_policy != "All Policy Groups":
    period_df = period_df[
        period_df["Policy_Group"] == selected_policy
    ]

if selected_reviewer != "All Reviewers":
    period_df = period_df[
        period_df["Reviewer"] == selected_reviewer
    ]


pip_filtered = filter_pip_data(
    pip_df,
    selected_specialist,
    selected_policy,
    selected_reviewer,
    selected_month,
)

weekly_filtered = weekly_pip_df[
    weekly_pip_df["PIP_ID"].isin(pip_filtered["PIP_ID"])
].copy()


# Show active context clearly.
filter_context = []

if selected_specialist != "All Specialists":
    filter_context.append(selected_specialist)

if selected_policy != "All Policy Groups":
    filter_context.append(selected_policy)

if selected_reviewer != "All Reviewers":
    filter_context.append(selected_reviewer)

if selected_month != "All Months":
    filter_context.append(selected_month)

context_text = (
    " | ".join(filter_context)
    if filter_context
    else "All department records"
)

st.caption(
    f"Current view: {context_text} | Year: {selected_year}"
)

if filtered_df.empty:
    st.warning(
        "No records match the selected filters. Please adjust the filters."
    )
    st.stop()


# ------------------------------------------------------------
# VIEW MODE
# ------------------------------------------------------------

if selected_reviewer != "All Reviewers":
    view_mode = "reviewer"

elif selected_specialist != "All Specialists":
    view_mode = "specialist"

elif selected_policy != "All Policy Groups":
    view_mode = "policy"

else:
    view_mode = "department"


# ------------------------------------------------------------
# 01. DEPARTMENT OVERVIEW
# ------------------------------------------------------------

st.divider()
st.header("01. Department Overview")

if view_mode == "reviewer":

    st.caption(
        "Department-wide comparisons are hidden while an individual reviewer is selected."
    )

else:

    overview_latest = latest_per_reviewer(filtered_df)

    overview_average = filtered_df[
        "Monthly_Exam_Score_Percent"
    ].mean()

    overview_reviewers = filtered_df["Reviewer"].nunique()

    overview_certified = int(
        overview_latest["Certification_Status"].eq("Achieved").sum()
    )

    overview_authority = int(
        overview_latest["_Current_Authority"].sum()
    )

    overview_initial_authority = int(
        overview_latest["_Ever_Achieved_Authority"].sum()
    )

    c1, c2, c3, c4, c5 = st.columns(5)

    c1.metric(
        "Average examination score",
        pct(overview_average),
    )

    c2.metric(
        "Reviewers in selected period",
        f"{overview_reviewers:,}",
    )

    c3.metric(
        "Live Queue Accuracy achieved",
        f"{overview_certified:,} / {len(overview_latest):,}",
        pct(safe_rate(overview_certified, len(overview_latest))),
    )

    c4.metric(
        "Initial authority",
        f"{overview_initial_authority:,} / {len(overview_latest):,}",
        pct(safe_rate(overview_initial_authority, len(overview_latest))),
    )

    c5.metric(
        "Active authority",
        f"{overview_authority:,} / {len(overview_latest):,}",
        pct(safe_rate(overview_authority, len(overview_latest))),
    )

    overview_trend_source = (
        filtered_df
        if selected_month != "All Months"
        else period_df
    )

    month_trend = (
        overview_trend_source.groupby(
            ["Month_Number", "Month"],
            as_index=False,
        )
        .agg(
            Average_Score=("Monthly_Exam_Score_Percent", "mean"),
            Reviewers=("Reviewer", "nunique"),
        )
        .sort_values("Month_Number")
    )

    if not month_trend.empty:

        fig = px.line(
            month_trend,
            x="Month",
            y="Average_Score",
            markers=True,
            title="Monthly Average Examination Score",
            category_orders={"Month": MONTH_ORDER},
            color_discrete_sequence=[PURPLE],
            hover_data=["Reviewers"],
        )

        fig.add_hline(
            y=90,
            line_dash="dash",
            line_color=AMBER,
            annotation_text="90% Live Queue Accuracy threshold",
        )

        fig.update_layout(
            yaxis_title="Average score (%)",
            xaxis_title="",
        )

        st.plotly_chart(
            chart_layout(fig, 400),
            width="stretch",
        )

    dynamic_commentary(
        filtered_df,
        "Department overview",
        selected_month,
        period_df,
    )


# ------------------------------------------------------------
# 02. SPECIALIST PERFORMANCE
# ------------------------------------------------------------

st.divider()
st.header("02. Enablement Specialist Performance")

if view_mode == "reviewer":

    st.info(
        "Specialist-level comparisons are not displayed in an individual reviewer view. "
        "The selected reviewer's specialist and policy affiliation are shown in the reviewer section."
    )

else:

    specialist_view = period_df.copy()

    specialist_monthly_source = (
        specialist_view[specialist_view["Month"] == selected_month]
        if selected_month != "All Months"
        else specialist_view
    )

    specialist_monthly = (
        specialist_monthly_source.groupby(
            [
                "Month_Number",
                "Month",
                "Enablement_Specialist",
                "Policy_Group",
            ],
            as_index=False,
        )
        .agg(
            Reviewers_Monitored=("Reviewer", "nunique"),
            Average_Exam_Score=("Monthly_Exam_Score_Percent", "mean"),
            PIP_Triggers=("_PIP_Trigger", "sum"),
            Active_Authority_Rate=(
                "_Current_Authority",
                lambda x: x.mean() * 100,
            ),
            Live_Queue_Accuracy_Rate=(
                "Certification_Status",
                lambda x: x.eq("Achieved").mean() * 100,
            ),
            Initial_Authority_Rate=(
                "_Initial_Authority",
                lambda x: x.mean() * 100,
            ),
        )
        .sort_values("Month_Number")
    )

    specialist_annual = (
        specialist_view.groupby(
            ["Enablement_Specialist", "Policy_Group"],
            as_index=False,
        )
        .agg(
            Reviewer_Months=("Reviewer", "size"),
            Unique_Reviewers=("Reviewer", "nunique"),
            Average_Exam_Score=("Monthly_Exam_Score_Percent", "mean"),
            PIP_Triggers=("_PIP_Trigger", "sum"),
        )
    )

    specialist_latest = latest_per_reviewer(specialist_view)

    specialist_status = (
        specialist_latest.groupby(
            "Enablement_Specialist",
            as_index=False,
        )
        .agg(
            Reviewers=("Reviewer", "nunique"),
            Certified=(
                "Certification_Status",
                lambda x: x.eq("Achieved").sum(),
            ),
            Initial_Authority=("_Ever_Achieved_Authority", "sum"),
            Active_Authority=("_Current_Authority", "sum"),
        )
    )

    specialist_annual = specialist_annual.merge(
        specialist_status,
        on="Enablement_Specialist",
        how="left",
    )

    specialist_annual["Live_Queue_Accuracy_Rate"] = (
        specialist_annual["Certified"]
        / specialist_annual["Reviewers"].replace(0, np.nan)
        * 100
    )

    specialist_annual["Authority_Retention_Rate"] = (
        specialist_annual["Active_Authority"]
        / specialist_annual["Reviewers"].replace(0, np.nan)
        * 100
    )

    if selected_specialist == "All Specialists":

        if not specialist_monthly.empty:

            fig = px.line(
                specialist_monthly,
                x="Month",
                y="Average_Exam_Score",
                color="Enablement_Specialist",
                markers=True,
                color_discrete_map=SPECIALIST_COLOURS,
                category_orders={"Month": MONTH_ORDER},
                hover_data=[
                    "Policy_Group",
                    "Reviewers_Monitored",
                ],
                title="Monthly Average Examination Score by Specialist",
            )

            fig.add_hline(
                y=90,
                line_dash="dash",
                line_color=AMBER,
            )

            st.plotly_chart(
                chart_layout(fig, 460),
                width="stretch",
            )

        col_a, col_b = st.columns(2)

        with col_a:

            fig = px.bar(
                specialist_annual.sort_values("Average_Exam_Score"),
                x="Average_Exam_Score",
                y="Enablement_Specialist",
                orientation="h",
                color="Enablement_Specialist",
                color_discrete_map=SPECIALIST_COLOURS,
                title="Average Examination Score by Specialist",
            )

            fig.add_vline(
                x=90,
                line_dash="dash",
                line_color=AMBER,
            )

            fig.update_layout(
                showlegend=False,
                xaxis_title="Average score (%)",
            )

            st.plotly_chart(
                chart_layout(fig, 420),
                width="stretch",
            )

        with col_b:

            fig = px.bar(
                specialist_annual.sort_values("Unique_Reviewers"),
                x="Unique_Reviewers",
                y="Enablement_Specialist",
                orientation="h",
                color="Enablement_Specialist",
                color_discrete_map=SPECIALIST_COLOURS,
                title="Unique Reviewer Coverage",
            )

            fig.update_layout(
                showlegend=False,
                xaxis_title="Reviewers",
            )

            st.plotly_chart(
                chart_layout(fig, 420),
                width="stretch",
            )

        display_specialist = specialist_annual.rename(
            columns={
                "Enablement_Specialist": "Enablement Specialist",
                "Policy_Group": "Policy Group",
                "Reviewer_Months": "Reviewer-month records",
                "Unique_Reviewers": "Unique reviewers",
                "Average_Exam_Score": "Average exam score (%)",
                "PIP_Triggers": "PIP triggers",
                "Certified": "Reviewers who achieved Live Queue Accuracy",
                "Initial_Authority": "Initial authority",
                "Active_Authority": "Active authority",
                "Live_Queue_Accuracy_Rate": "Live Queue Accuracy achieved (%)",
                "Authority_Retention_Rate": "Authority retention (%)",
            }
        )

        st.dataframe(
            display_specialist.round(2),
            width="stretch",
            hide_index=True,
        )

    else:

        selected_specialist_monthly = specialist_monthly[
            specialist_monthly["Enablement_Specialist"] == selected_specialist
        ]

        selected_specialist_annual = specialist_annual[
            specialist_annual["Enablement_Specialist"] == selected_specialist
        ]

        if not selected_specialist_monthly.empty:

            fig = px.line(
                selected_specialist_monthly,
                x="Month",
                y="Average_Exam_Score",
                markers=True,
                title=f"{selected_specialist}: Monthly Average Examination Score",
                category_orders={"Month": MONTH_ORDER},
                color_discrete_sequence=[PURPLE],
            )

            fig.add_hline(
                y=90,
                line_dash="dash",
                line_color=AMBER,
            )

            st.plotly_chart(
                chart_layout(fig, 390),
                width="stretch",
            )

        st.dataframe(
            selected_specialist_annual.round(2),
            width="stretch",
            hide_index=True,
        )

    dynamic_commentary(
        period_df,
        "Specialist performance",
        selected_month,
        period_df,
    )


# ------------------------------------------------------------
# 03. POLICY GROUP PERFORMANCE
# ------------------------------------------------------------

st.divider()
st.header("03. Policy Group Performance")

if view_mode == "reviewer":

    st.info(
        "Policy-group comparisons are hidden in the individual reviewer view."
    )

else:

    policy_monthly_source = (
        period_df[period_df["Month"] == selected_month]
        if selected_month != "All Months"
        else period_df
    )

    policy_monthly = (
        policy_monthly_source.groupby(
            [
                "Month_Number",
                "Month",
                "Policy_Group",
                "Enablement_Specialist",
            ],
            as_index=False,
        )
        .agg(
            Reviewers_Monitored=("Reviewer", "nunique"),
            Average_Exam_Score=("Monthly_Exam_Score_Percent", "mean"),
            PIP_Triggers=("_PIP_Trigger", "sum"),
            Active_Authority_Rate=(
                "_Current_Authority",
                lambda x: x.mean() * 100,
            ),
            Live_Queue_Accuracy_Rate=(
                "Certification_Status",
                lambda x: x.eq("Achieved").mean() * 100,
            ),
        )
        .sort_values("Month_Number")
    )

    policy_annual = (
        period_df.groupby(
            ["Policy_Group", "Enablement_Specialist"],
            as_index=False,
        )
        .agg(
            Reviewer_Months=("Reviewer", "size"),
            Unique_Reviewers=("Reviewer", "nunique"),
            Average_Exam_Score=("Monthly_Exam_Score_Percent", "mean"),
            PIP_Triggers=("_PIP_Trigger", "sum"),
        )
    )

    if selected_policy == "All Policy Groups":

        if not policy_monthly.empty:

            fig = px.line(
                policy_monthly,
                x="Month",
                y="Average_Exam_Score",
                color="Policy_Group",
                markers=True,
                category_orders={"Month": MONTH_ORDER},
                title="Monthly Average Examination Score by Policy Group",
            )

            fig.add_hline(
                y=90,
                line_dash="dash",
                line_color=AMBER,
            )

            st.plotly_chart(
                chart_layout(fig, 450),
                width="stretch",
            )

        fig = px.bar(
            policy_annual.sort_values("Average_Exam_Score"),
            x="Average_Exam_Score",
            y="Policy_Group",
            orientation="h",
            color="Policy_Group",
            title="Average Examination Score by Policy Group",
        )

        fig.add_vline(
            x=90,
            line_dash="dash",
            line_color=AMBER,
        )

        fig.update_layout(
            showlegend=False,
            xaxis_title="Average score (%)",
        )

        st.plotly_chart(
            chart_layout(fig, 420),
            width="stretch",
        )

        st.dataframe(
            policy_annual.round(2),
            width="stretch",
            hide_index=True,
        )

    else:

        selected_policy_monthly = policy_monthly[
            policy_monthly["Policy_Group"] == selected_policy
        ]

        selected_policy_annual = policy_annual[
            policy_annual["Policy_Group"] == selected_policy
        ]

        if not selected_policy_monthly.empty:

            fig = px.line(
                selected_policy_monthly,
                x="Month",
                y="Average_Exam_Score",
                markers=True,
                title=f"{selected_policy}: Monthly Average Examination Score",
                category_orders={"Month": MONTH_ORDER},
                color_discrete_sequence=[PURPLE],
            )

            fig.add_hline(
                y=90,
                line_dash="dash",
                line_color=AMBER,
            )

            st.plotly_chart(
                chart_layout(fig, 390),
                width="stretch",
            )

        st.dataframe(
            selected_policy_annual.round(2),
            width="stretch",
            hide_index=True,
        )

    dynamic_commentary(
        period_df,
        "Policy group performance",
        selected_month,
        period_df,
    )


# ------------------------------------------------------------
# 04. INDIVIDUAL REVIEWER PERFORMANCE
# ------------------------------------------------------------

st.divider()
st.header("04. Individual Reviewer Performance")

if view_mode == "reviewer":

    reviewer_all = period_df.sort_values("Month_Number").copy()
    reviewer_selected = filtered_df.sort_values("Month_Number").copy()

    reviewer_latest = latest_per_reviewer(
        reviewer_selected
    ).iloc[0]

    st.subheader(selected_reviewer)

    st.caption(
        f"{reviewer_latest['Enablement_Specialist']} | "
        f"{reviewer_latest['Policy_Group']}"
    )

    r1, r2, r3, r4 = st.columns(4)

    r1.metric(
        "Average exam score",
        pct(reviewer_selected["Monthly_Exam_Score_Percent"].mean()),
    )

    r2.metric(
        "Latest exam score",
        pct(reviewer_latest["Monthly_Exam_Score_Percent"]),
    )

    r3.metric(
        "Live Queue Accuracy",
        str(reviewer_latest["Certification_Status"]),
    )

    r4.metric(
        "Current authority",
        "Active" if reviewer_latest["_Current_Authority"] else "Inactive",
    )

    if not reviewer_all.empty:

        fig = px.line(
            reviewer_all,
            x="Month",
            y="Monthly_Exam_Score_Percent",
            markers=True,
            title="Monthly Examination Score History",
            category_orders={"Month": MONTH_ORDER},
            color_discrete_sequence=[PURPLE],
            hover_data=[
                "Consecutive_Low_Scores",
                "Authority_Status_Change",
            ],
        )

        fig.add_hline(
            y=90,
            line_dash="dash",
            line_color=AMBER,
        )

        fig.update_layout(
            yaxis_title="Exam score (%)",
            xaxis_title="",
        )

        st.plotly_chart(
            chart_layout(fig, 390),
            width="stretch",
        )

    reviewer_history_cols = [
        "Month",
        "Monthly_Exam_Score_Percent",
        "Certification_Status",
        "Certification_Attempts_To_Date",
        "Initial_Authority_Achieved",
        "Current_Authority_Active",
        "Consecutive_Low_Scores",
        "PIP_Trigger",
        "PIP_Pending",
        "Authority_Status_Change",
    ]

    reviewer_history_display = reviewer_selected[
        reviewer_history_cols
    ].rename(
        columns={
            "Monthly_Exam_Score_Percent": "Monthly Live Queue Accuracy (%)",
            "Certification_Status": "Live Queue Accuracy Achieved",
            "Certification_Attempts_To_Date": "Monthly Exams Until First 90%",
            "Initial_Authority_Achieved": "Initial Authority Achieved",
            "Current_Authority_Active": "Current Authority Active",
            "Consecutive_Low_Scores": "Consecutive Monthly Scores Below 90%",
            "PIP_Trigger": "PIP Trigger",
            "PIP_Pending": "PIP Pending",
            "Authority_Status_Change": "Authority Status Change",
        }
    )

    st.dataframe(
        reviewer_history_display,
        width="stretch",
        hide_index=True,
    )

    dynamic_commentary(
        reviewer_selected,
        "Reviewer performance",
        selected_month,
        reviewer_all,
    )

else:

    st.info(
        "Select an individual reviewer in the filters to open the detailed reviewer view."
    )


# ------------------------------------------------------------
# 05. LIVE QUEUE ACCURACY
# ------------------------------------------------------------

st.divider()
st.header("05. Live Queue Accuracy")

if view_mode == "reviewer":

    accuracy_latest = latest_per_reviewer(filtered_df)

    if not accuracy_latest.empty:

        row = accuracy_latest.iloc[0]

        st.metric(
            "Live Queue Accuracy",
            row["Certification_Status"],
        )

        st.caption(
            f"First Live Queue Accuracy achievement (90% or above): "
            f"{row['Certification_Month']}"
        )

        add_commentary(
            "Live Queue Accuracy milestone",
            [
                "The reviewer achieves the Live Queue Accuracy milestone after their first monthly exam score of 90% or above. This milestone is permanent.",
                f"The reviewer first achieved the Live Queue Accuracy threshold in {row['Certification_Month']}.",
            ],
        )

else:

    accuracy_source = period_df.copy()

    if selected_month != "All Months":
        selected_month_number = MONTH_ORDER.index(selected_month) + 1
        accuracy_source = accuracy_source[
            accuracy_source["Month_Number"] <= selected_month_number
        ]

    if not accuracy_source.empty:

        accuracy_monthly = (
            accuracy_source.groupby(
                ["Month_Number", "Month"],
                as_index=False,
            )
            .agg(
                New_Achievements=("_New_Certification", "sum"),
            )
            .sort_values("Month_Number")
        )

        first_achievement = (
            accuracy_source[accuracy_source["_New_Certification"]]
            .groupby("Reviewer")["Month_Number"]
            .min()
        )

        accuracy_monthly["Cumulative_Achievements"] = (
            accuracy_monthly["Month_Number"].map(
                lambda month_no: int(
                    (first_achievement <= month_no).sum()
                )
            )
        )

        fig = go.Figure()

        fig.add_trace(
            go.Bar(
                x=accuracy_monthly["Month"],
                y=accuracy_monthly["New_Achievements"],
                name="First Live Queue Accuracy achievements",
                marker_color=LAVENDER,
            )
        )

        fig.add_trace(
            go.Scatter(
                x=accuracy_monthly["Month"],
                y=accuracy_monthly["Cumulative_Achievements"],
                name="Cumulative reviewers who achieved Live Queue Accuracy",
                mode="lines+markers",
                line=dict(color=PURPLE, width=3),
                yaxis="y2",
            )
        )

        fig.update_layout(
            title="First Live Queue Accuracy Achievements and Cumulative Reviewers",
            xaxis_title="",
            yaxis=dict(
                title="First Live Queue Accuracy achievements",
                rangemode="tozero",
            ),
            yaxis2=dict(
                title="Cumulative reviewers who achieved Live Queue Accuracy",
                overlaying="y",
                side="right",
                rangemode="tozero",
            ),
            legend=dict(
                orientation="h",
                yanchor="bottom",
                y=1.02,
                xanchor="right",
                x=1,
            ),
        )

        st.plotly_chart(
            chart_layout(fig, 420),
            width="stretch",
        )

        st.dataframe(
            accuracy_monthly,
            width="stretch",
            hide_index=True,
        )

        latest_accuracy = latest_per_reviewer(accuracy_source)

        total_achieved = int(
            latest_accuracy["Certification_Status"].eq("Achieved").sum()
        )

        add_commentary(
            "Live Queue Accuracy observations",
            [
                f"{total_achieved} of {len(latest_accuracy)} reviewers in the selected population have achieved the Live Queue Accuracy threshold.",
                "Once achieved, the initial Live Queue Accuracy milestone is permanent. Later monthly scores below 90% do not remove it.",
                "The monthly bars show first-time Live Queue Accuracy achievements. The line shows the cumulative number of reviewers who have achieved the threshold.",
            ],
        )

    else:

        render_empty(
            "No Live Queue Accuracy records match the selected filters."
        )


# ------------------------------------------------------------
# 06. ACTIVE AUTHORITY RETENTION
# ------------------------------------------------------------

st.divider()
st.header("06. Active Authority Retention")

if view_mode == "reviewer":

    authority_period = (
        reviewer_selected
        if selected_month != "All Months"
        else reviewer_all
    )

    authority_history = authority_period[
        [
            "Month",
            "Monthly_Exam_Score_Percent",
            "Initial_Authority_Achieved",
            "Current_Authority_Active",
            "Authority_Status_Change",
        ]
    ].copy()

    st.dataframe(
        authority_history,
        width="stretch",
        hide_index=True,
    )

    add_commentary(
        "Reviewer authority history",
        [
            "After achieving the initial Live Queue Accuracy threshold, a reviewer gains or regains authority at 95% or above.",
            "Once authority is active, a monthly score of 90% or above retains it. A score below 90% removes it immediately.",
            f"Latest authority status: {'Active' if reviewer_latest['_Current_Authority'] else 'Inactive'}.",
        ],
    )

else:

    authority_view = period_df.copy()

    if selected_month != "All Months":
        authority_view = authority_view[
            authority_view["Month"] == selected_month
        ]

    authority_monthly = (
        authority_view.groupby(
            ["Month_Number", "Month"],
            as_index=False,
        )
        .agg(
            Reviewers_Monitored=("Reviewer", "nunique"),
            Initial_Authority_Achievements=("_Initial_Authority", "sum"),
            Active_Authority_Reviewers=("_Current_Authority", "sum"),
            Authority_Losses=(
                "Authority_Status_Change",
                lambda x: x.eq(
                    "Authority Lost After Monthly Score Below 90%"
                ).sum(),
            ),
            Monthly_Exam_Regains=(
                "Authority_Status_Change",
                lambda x: x.eq(
                    "Authority Regained Through Monthly Exam"
                ).sum(),
            ),
        )
        .sort_values("Month_Number")
    )

    authority_monthly["Active_Authority_Rate"] = (
        authority_monthly["Active_Authority_Reviewers"]
        / authority_monthly["Reviewers_Monitored"].replace(0, np.nan)
        * 100
    )

    if not authority_monthly.empty:

        fig = px.line(
            authority_monthly,
            x="Month",
            y="Active_Authority_Rate",
            markers=True,
            title="Monthly Active Authority Retention",
            category_orders={"Month": MONTH_ORDER},
            color_discrete_sequence=[PURPLE],
        )

        fig.add_hline(
            y=90,
            line_dash="dash",
            line_color=AMBER,
        )

        st.plotly_chart(
            chart_layout(fig, 400),
            width="stretch",
        )

        st.dataframe(
            authority_monthly.round(2),
            width="stretch",
            hide_index=True,
        )

    add_commentary(
        "Authority rules",
        [
            "After achieving the initial Live Queue Accuracy threshold, a reviewer needs 95% or above to gain authority for the first time or regain it after a loss.",
            "An authority holder retains authority with a monthly score of 90% or above.",
            "A monthly score below 90% causes immediate authority loss. PIP entry does not cause a second loss event because authority is already inactive.",
            "Passing a PIP does not automatically restore authority. A subsequent monthly score of 95% or above is required.",
        ],
    )


# ------------------------------------------------------------
# 07. PIP MANAGEMENT
# ------------------------------------------------------------

st.divider()
st.header("07. Performance Improvement Plan (PIP) Management")

st.caption(
    "PIP cases are taken from PIP Analysis. Individual assessment attempts and scores "
    "are taken from Weekly PIP Assessments. Monthly examination scores are not used as "
    "substitutes for PIP assessment scores."
)

if pip_filtered.empty:

    render_empty("No PIP cases match the selected filters.")

else:

    pip_total = pip_filtered["PIP_ID"].nunique()

    pip_success = int(
        pip_filtered["PIP_Status"].eq("Successful").sum()
    )

    pip_failed = int(
        pip_filtered["PIP_Status"].eq("Failed").sum()
    )

    pip_repeat = int(
        pip_filtered["Repeat_PIP"].sum()
    )

    pending_source = dashboard_df[
        (dashboard_df["Year"] == selected_year)
        & dashboard_df["PIP_ID"].notna()
        & dashboard_df["PIP_ID"].astype(str).str.strip().ne("")
    ].copy()

    if selected_specialist != "All Specialists":
        pending_source = pending_source[
            pending_source["Enablement_Specialist"] == selected_specialist
        ]

    if selected_policy != "All Policy Groups":
        pending_source = pending_source[
            pending_source["Policy_Group"] == selected_policy
        ]

    if selected_reviewer != "All Reviewers":
        pending_source = pending_source[
            pending_source["Reviewer"] == selected_reviewer
        ]

    if selected_month != "All Months":
        pending_month_number = MONTH_ORDER.index(selected_month) + 1

        pending_source = pending_source[
            pending_source["Month_Number"] <= pending_month_number
        ]

    latest_monthly_pip_state = (
        pending_source.sort_values("Month_Number")
        .drop_duplicates("PIP_ID", keep="last")
        [["PIP_ID", "PIP_Pending"]]
        .rename(
            columns={
                "PIP_Pending": "Latest_Monthly_PIP_Pending_Flag"
            }
        )
    )

    pip_display = pip_filtered.merge(
        latest_monthly_pip_state,
        on="PIP_ID",
        how="left",
    )

    pending_flag_cases = int(
        pip_display["Latest_Monthly_PIP_Pending_Flag"]
        .fillna(False)
        .sum()
    )

    p1, p2, p3, p4, p5 = st.columns(5)

    p1.metric("PIP cases", pip_total)

    p2.metric(
        "Successful PIPs",
        pip_success,
        pct(safe_rate(pip_success, pip_total)),
    )

    p3.metric(
        "Failed PIPs",
        pip_failed,
        pct(safe_rate(pip_failed, pip_total)),
    )

    p4.metric("Repeat PIPs", pip_repeat)

    p5.metric(
        "Latest monthly pending flag",
        pending_flag_cases,
    )

    attempt_summary = (
        weekly_filtered.groupby(
            "Attempt_Number",
            as_index=False,
        )
        .agg(
            Assessment_Records=("PIP_ID", "size"),
            Successful_Assessments=(
                "Assessment_Outcome",
                lambda x: x.eq("Successful").sum(),
            ),
            Unsuccessful_Assessments=(
                "Assessment_Outcome",
                lambda x: x.eq("Unsuccessful").sum(),
            ),
        )
        .sort_values("Attempt_Number")
    )

    if not attempt_summary.empty:

        attempt_summary["Success_Rate"] = (
            attempt_summary["Successful_Assessments"]
            / attempt_summary["Assessment_Records"]
            * 100
        )

        fig = px.bar(
            attempt_summary,
            x="Attempt_Number",
            y=[
                "Successful_Assessments",
                "Unsuccessful_Assessments",
            ],
            barmode="stack",
            title="PIP Assessment Outcomes by Attempt",
            color_discrete_map={
                "Successful_Assessments": PURPLE,
                "Unsuccessful_Assessments": LAVENDER,
            },
        )

        st.plotly_chart(
            chart_layout(fig, 380),
            width="stretch",
        )

        st.dataframe(
            attempt_summary.round(2),
            width="stretch",
            hide_index=True,
        )

    pip_by_specialist = (
        pip_filtered.groupby(
            ["Enablement_Specialist", "Policy_Group"],
            as_index=False,
        )
        .agg(
            PIP_Cases=("PIP_ID", "nunique"),
            Successful=(
                "PIP_Status",
                lambda x: x.eq("Successful").sum(),
            ),
            Failed=(
                "PIP_Status",
                lambda x: x.eq("Failed").sum(),
            ),
        )
    )

    if not pip_by_specialist.empty:

        st.subheader(
            "PIP Outcomes by Enablement Specialist and Policy Group"
        )

        fig = px.bar(
            pip_by_specialist,
            x="Enablement_Specialist",
            y=["Successful", "Failed"],
            barmode="stack",
            color_discrete_map={
                "Successful": PURPLE,
                "Failed": RED,
            },
            hover_data=["Policy_Group", "PIP_Cases"],
            title="Successful and Failed PIP Cases by Specialist",
        )

        st.plotly_chart(
            chart_layout(fig, 380),
            width="stretch",
        )

        st.dataframe(
            pip_by_specialist,
            width="stretch",
            hide_index=True,
        )

    pip_detail = pip_display[
        [
            "PIP_ID",
            "Reviewer",
            "Enablement_Specialist",
            "Policy_Group",
            "First_Low_Month",
            "Trigger_Month",
            "PIP_Start_Month",
            "Repeat_PIP",
            "Total_Assessment_Attempts",
            "First_Assessment_Score",
            "Final_Assessment_Score",
            "PIP_Status",
            "Latest_Monthly_PIP_Pending_Flag",
            "Authority_Outcome",
            "Monthly_Exam_Record_Available",
        ]
    ].copy()

    st.subheader("PIP Case Register")

    st.dataframe(
        pip_detail.sort_values(
            ["PIP_Start_Month", "Reviewer"]
        ),
        width="stretch",
        hide_index=True,
    )

    st.subheader("Individual PIP Assessment Records")

    if not weekly_filtered.empty:

        assessment_detail = weekly_filtered[
            [
                "PIP_ID",
                "Reviewer",
                "Enablement_Specialist",
                "Policy_Group",
                "Assessment_Week",
                "Attempt_Number",
                "Assessment_Score_Percent",
                "Assessment_Outcome",
                "PIP_Final_Status",
            ]
        ].sort_values(
            ["Reviewer", "PIP_ID", "Attempt_Number"]
        )

        st.dataframe(
            assessment_detail,
            width="stretch",
            hide_index=True,
        )

    else:

        render_empty(
            "No individual assessment records match the selected PIP cases."
        )

    add_commentary(
        "PIP management observations",
        [
            f"{pip_total} PIP cases are included in the selected filter context.",
            f"{pip_success} cases are recorded as successful and {pip_failed} as failed.",
            f"{pip_repeat} cases are marked as repeat PIPs.",
            "A PIP assessment passes only when its score is above 95%. A score of exactly 95% is unsuccessful.",
            "A reviewer entering a PIP has already lost authority because their monthly live-queue performance has fallen below 90%.",
            "Passing a PIP does not automatically restore authority. The reviewer must subsequently achieve 95% or above in a monthly exam.",
        ],
    )


# ------------------------------------------------------------
# 08. TRAINING EFFECTIVENESS AND AI COACHING
# ------------------------------------------------------------

st.divider()
st.header("08. Training Effectiveness and AI Coaching")

coaching_view = (
    filtered_df
    if selected_month != "All Months"
    else period_df
).copy()

coaching_view["Coaching_Group"] = np.where(
    coaching_view["_AI_Coaching"],
    "After coaching tool implementation",
    "Before coaching tool implementation",
)

coaching_summary = (
    coaching_view.groupby(
        "Coaching_Group",
        as_index=False,
    )
    .agg(
        Reviewer_Months=("Reviewer", "size"),
        Reviewers=("Reviewer", "nunique"),
        Average_Exam_Score=("Monthly_Exam_Score_Percent", "mean"),
    )
)

if not coaching_summary.empty:

    fig = px.bar(
        coaching_summary,
        x="Coaching_Group",
        y="Average_Exam_Score",
        text_auto=".2f",
        color="Coaching_Group",
        color_discrete_map={
            "Before coaching tool implementation": LAVENDER,
            "After coaching tool implementation": PURPLE,
        },
        title="Average Examination Score Before and After Coaching Tool Implementation",
    )

    fig.update_layout(
        showlegend=False,
        yaxis_title="Average exam score (%)",
        xaxis_title="",
    )

    st.plotly_chart(
        chart_layout(fig, 390),
        width="stretch",
    )

    st.dataframe(
        coaching_summary.round(2),
        width="stretch",
        hide_index=True,
    )

    before = coaching_view.loc[
        ~coaching_view["_AI_Coaching"],
        "Monthly_Exam_Score_Percent",
    ].mean()

    after = coaching_view.loc[
        coaching_view["_AI_Coaching"],
        "Monthly_Exam_Score_Percent",
    ].mean()

    if pd.notna(before) and pd.notna(after):

        change = after - before

        add_commentary(
            "Coaching comparison in the selected filters",
            [
                f"Average score before implementation: {before:.2f}%.",
                f"Average score after coaching tool implementation: {after:.2f}%.",
                f"Observed difference: {change:+.2f} percentage points.",
                "This filtered descriptive comparison is not, by itself, a causal estimate. Refer to the validated statistical analysis below for inferential findings.",
            ],
        )


# ------------------------------------------------------------
# 09. STATISTICAL FINDINGS
# ------------------------------------------------------------

st.divider()
st.header("09. Statistical Findings")

st.caption(
    "The following results are the validated findings recorded in the supplied "
    "applied-statistics work. They are shown independently of interactive filters."
)

st.dataframe(
    pd.DataFrame(VALIDATED_STATISTICS),
    width="stretch",
    hide_index=True,
)

with st.expander("Statistical interpretation and limitations"):

    st.write(
        "The paired before-and-after result indicates an average improvement of "
        "4.63 percentage points among the 64 paired observations, with p < 0.001 "
        "and a large effect size (d = 1.215). This supports a statistically significant "
        "difference in the paired sample, but does not by itself establish that the "
        "coaching tool alone caused the improvement."
    )

    st.write(
        "The Kruskal-Wallis and Mann-Whitney results are not statistically significant "
        "at the conventional 0.05 level. The Spearman result is statistically significant "
        "but represents a weak negative association."
    )


# ------------------------------------------------------------
# 10. MANAGEMENT INSIGHTS
# ------------------------------------------------------------

st.divider()
st.header("10. Management Insights and Commentary")

st.caption(
    "Flags below are transparent data indicators. They are not automated performance "
    "decisions and should be interpreted alongside reviewer context."
)

flag_source = (
    filtered_df
    if selected_month != "All Months"
    else period_df
)

flag_population = latest_per_reviewer(flag_source).copy()

if flag_population.empty:

    render_empty(
        "No reviewer records are available for management insights."
    )

else:

    flag_population["Low_Latest_Exam"] = (
        flag_population["Monthly_Exam_Score_Percent"] < 90
    )

    flag_population["Authority_Inactive"] = (
        ~flag_population["_Current_Authority"]
    )

    if not weekly_filtered.empty:

        latest_pip_attempt = (
            weekly_filtered.sort_values(
                ["PIP_ID", "Attempt_Number"]
            )
            .drop_duplicates("PIP_ID", keep="last")
        )

        latest_unsuccessful_reviewers = set(
            latest_pip_attempt.loc[
                latest_pip_attempt["Assessment_Outcome"].eq("Unsuccessful"),
                "Reviewer",
            ].tolist()
        )

    else:

        latest_unsuccessful_reviewers = set()

    flag_population["Latest_PIP_Attempt_Unsuccessful"] = (
        flag_population["Reviewer"].isin(
            latest_unsuccessful_reviewers
        )
    )

    flag_population["Management_Indicators"] = (
        flag_population.apply(
            lambda row: "; ".join(
                [
                    label
                    for condition, label in [
                        (
                            row["Low_Latest_Exam"],
                            "Latest exam below 90%",
                        ),
                        (
                            row["Authority_Inactive"],
                            "Authority inactive",
                        ),
                        (
                            row["Latest_PIP_Attempt_Unsuccessful"],
                            "Latest PIP assessment unsuccessful",
                        ),
                    ]
                    if condition
                ]
            ),
            axis=1,
        )
    )

    flag_population["Indicator_Count"] = (
        flag_population[
            [
                "Low_Latest_Exam",
                "Authority_Inactive",
                "Latest_PIP_Attempt_Unsuccessful",
            ]
        ]
        .sum(axis=1)
    )

    flag_population["Management_Status"] = np.select(
        [
            flag_population["Indicator_Count"] >= 2,
            flag_population["Indicator_Count"] == 1,
        ],
        ["Medium", "Review"],
        default="No Flag",
    )

    high_count = 0

    medium_count = int(
        (flag_population["Indicator_Count"] >= 2).sum()
    )

    review_count = int(
        (flag_population["Indicator_Count"] == 1).sum()
    )

    no_flag_count = int(
        (flag_population["Indicator_Count"] == 0).sum()
    )

    m1, m2, m3, m4 = st.columns(4)

    m1.metric("High", high_count)
    m2.metric("Medium", medium_count)
    m3.metric("Review", review_count)
    m4.metric("No Flag", no_flag_count)

    flag_table = flag_population[
        [
            "Reviewer",
            "Enablement_Specialist",
            "Policy_Group",
            "Month",
            "Monthly_Exam_Score_Percent",
            "Current_Authority_Active",
            "Management_Indicators",
            "Management_Status",
        ]
    ].rename(
        columns={
            "Enablement_Specialist": "Enablement Specialist",
            "Policy_Group": "Policy Group",
            "Monthly_Exam_Score_Percent": "Latest exam score (%)",
            "Current_Authority_Active": "Authority active",
        }
    )

    st.dataframe(
        flag_table.sort_values(
            ["Management_Status", "Reviewer"],
            ascending=[True, True],
        ),
        width="stretch",
        hide_index=True,
    )

    add_commentary(
        "Management interpretation",
        [
            f"{medium_count} reviewers have two or more indicators and are classified Medium.",
            f"{review_count} reviewers have one indicator and are classified Review.",
            f"{no_flag_count} reviewers have none of the three indicators and are classified No Flag.",
            "No separate High trigger was defined in the validated flag logic, so the High category is zero.",
            "The indicators are: latest monthly examination score below 90%, inactive authority, and an unsuccessful latest recorded PIP assessment for a PIP included in the selected filter context.",
            "A reviewer with no current indicator is not necessarily risk-free. Reviewers should still be assessed using the full performance history and operational context.",
        ],
    )


# ------------------------------------------------------------
# DATA QUALITY AND DEFINITIONS
# ------------------------------------------------------------

st.divider()

with st.expander("Data definitions, validation and limitations"):

    st.markdown(
        """
        **Source worksheets**
        - Monthly reviewer performance: January to December.
        - PIP case-level status: PIP Analysis.
        - Individual assessment attempts and scores: Weekly PIP Assessments.
        - Monthly authority trend: Authority Retention.
        - Annual and specialist/policy summaries: Annual Overview, Specialist Monthly,
          Specialist Yearly, Policy Monthly, Policy Yearly and Reviewer Annual Summary.

        **Operational thresholds**
        - Initial Live Queue Accuracy threshold: first monthly exam score of 90% or above.
        - PIP trigger: two consecutive monthly examination scores below 90%.
        - PIP assessment pass: strictly above 95%.
        - Maximum PIP assessment attempts: three.

        **Important interpretation**
        - Monthly examination scores and PIP assessment scores are separate measures.
        - PIP case identifiers and reviewer assignments come from PIP Analysis. Assessment outcomes are recalculated from Weekly PIP Assessments using the strict above-95% pass rule and three-attempt maximum.
        - The initial Live Queue Accuracy milestone and authority are calculated dynamically from the full chronological monthly examination history. The source workbook and monthly scores are not changed.
        - Two consecutive monthly examination scores below 90% trigger a PIP. A reviewer entering a PIP has already lost authority through the below-90% performance rule.
        - A PIP assessment passes only above 95%, with a maximum of three attempts. Passing a PIP does not automatically restore authority.
        - A reviewer must subsequently achieve 95% or above in a monthly exam to regain authority.
        - Management indicators are prompts for review, not automatic employment or authority decisions.
        - The specialist and policy display names use the agreed A–G project mapping.
        """
    )

st.caption(
    "2026 Training Effectiveness Dashboard | Source: 2026 Training Effectiveness Excel workbook | Portfolio project"
)
