import streamlit as st
import pandas as pd
import plotly.express as px

# ==========================================================
# PAGE CONFIGURATION
# ==========================================================

st.set_page_config(
    page_title="2026 Training Effectiveness Dashboard",
    page_icon="📊",
    layout="wide"
)

# ==========================================================
# DATA CONNECTION
# ==========================================================

CSV_URL = (
    "https://raw.githubusercontent.com/"
    "ruankellertavares/Data-Science-Portfolio/"
    "refs/heads/main/data/"
    "2026_Training_Effectiveness_Dashboard.csv"
)

PURPLE = "#4435F5"
PERIWINKLE = "#9184F5"
LAVENDER = "#C5B3DF"

SPECIALIST_COLOURS = [
    "#4435F5",
    "#008CBA",
    "#00A6A6",
    "#4C9F70",
    "#D69E2E",
    "#E07A5F",
    "#C05A8E"
]

MONTH_ORDER = [
    "January", "February", "March", "April",
    "May", "June", "July", "August",
    "September", "October", "November", "December"
]

REQUIRED_COLUMNS = [
    "Year",
    "Month_Number",
    "Month",
    "Reviewer",
    "Enablement_Specialist",
    "Policy_Group",
    "Monthly_Exam_Score_Percent",
    "Certification_Status",
    "Initial_Authority_Achieved",
    "Current_Authority_Active",
    "PIP_Trigger",
    "PIP_Pending",
    "PIP_ID"
]


@st.cache_data
def load_data():
    data = pd.read_csv(CSV_URL)

    missing_columns = [
        column for column in REQUIRED_COLUMNS
        if column not in data.columns
    ]

    if missing_columns:
        raise ValueError(
            f"Missing required CSV columns: {missing_columns}"
        )

    return data


def to_bool(series):
    return (
        series.astype(str)
        .str.strip()
        .str.lower()
        .isin(["true", "1", "yes"])
    )


try:
    dashboard_df = load_data()

except Exception as error:
    st.error(f"Unable to load the dashboard dataset: {error}")
    st.stop()


# ==========================================================
# DATA PREPARATION
# ==========================================================

dashboard_df["Month_Number"] = pd.to_numeric(
    dashboard_df["Month_Number"],
    errors="coerce"
)

dashboard_df["Monthly_Exam_Score_Percent"] = pd.to_numeric(
    dashboard_df["Monthly_Exam_Score_Percent"],
    errors="coerce"
)

dashboard_df["_Initial_Authority"] = to_bool(
    dashboard_df["Initial_Authority_Achieved"]
)

dashboard_df["_Current_Authority"] = to_bool(
    dashboard_df["Current_Authority_Active"]
)

dashboard_df["_PIP_Trigger"] = to_bool(
    dashboard_df["PIP_Trigger"]
)

dashboard_df["_PIP_Pending"] = to_bool(
    dashboard_df["PIP_Pending"]
)

dashboard_df["_AI_Coaching"] = to_bool(
    dashboard_df["AI_Coaching_Active"]
) if "AI_Coaching_Active" in dashboard_df.columns else False


# ==========================================================
# DASHBOARD HEADING
# ==========================================================

st.title("2026 Training Effectiveness Dashboard")

st.caption(
    "Department performance, specialist effectiveness, "
    "reviewer development and training outcomes"
)

st.divider()

st.success("Dashboard application loaded successfully.")


# ==========================================================
# DATASET OVERVIEW
# ==========================================================

col1, col2, col3 = st.columns(3)

col1.metric(
    "Reviewer-Month Records",
    f"{len(dashboard_df):,}"
)

col2.metric(
    "Unique Reviewers",
    dashboard_df["Reviewer"].nunique()
)

col3.metric(
    "Enablement Specialists",
    dashboard_df["Enablement_Specialist"].nunique()
)


# ==========================================================
# GLOBAL FILTERS
# ==========================================================

st.divider()
st.header("Dashboard Filters")

specialist_options = (
    ["All Specialists"]
    + sorted(
        dashboard_df["Enablement_Specialist"]
        .dropna()
        .unique()
        .tolist()
    )
)

month_options = ["All Months"] + [
    month for month in MONTH_ORDER
    if month in dashboard_df["Month"].unique()
]

reviewer_options = (
    ["All Reviewers"]
    + sorted(
        dashboard_df["Reviewer"]
        .dropna()
        .unique()
        .tolist()
    )
)

col1, col2, col3 = st.columns(3)

with col1:
    selected_specialist = st.selectbox(
        "Enablement Specialist",
        specialist_options
    )

with col2:
    selected_month = st.selectbox(
        "Month",
        month_options
    )

with col3:
    selected_reviewer = st.selectbox(
        "Reviewer",
        reviewer_options
    )


# ==========================================================
# APPLY GLOBAL FILTERS
# ==========================================================

base_df = dashboard_df.copy()

if selected_specialist != "All Specialists":
    base_df = base_df[
        base_df["Enablement_Specialist"]
        == selected_specialist
    ]

if selected_reviewer != "All Reviewers":
    base_df = base_df[
        base_df["Reviewer"] == selected_reviewer
    ]

filtered_df = base_df.copy()

if selected_month != "All Months":
    filtered_df = filtered_df[
        filtered_df["Month"] == selected_month
    ]


# ==========================================================
# 01. DEPARTMENT OVERVIEW
# ==========================================================

st.divider()
st.header("01. Department Overview")

if not filtered_df.empty:

    col1, col2, col3 = st.columns(3)

    col1.metric(
        "Average Assessment Score",
        f"{filtered_df['Monthly_Exam_Score_Percent'].mean():.2f}%"
    )

    col2.metric(
        "Reviewers",
        filtered_df["Reviewer"].nunique()
    )

    col3.metric(
        "Reviewer-Month Records",
        len(filtered_df)
    )

    department_monthly = (
        filtered_df.groupby(
            ["Month_Number", "Month"],
            as_index=False
        )
        .agg(
            Average_Score=(
                "Monthly_Exam_Score_Percent",
                "mean"
            )
        )
        .sort_values("Month_Number")
    )

    fig = px.line(
        department_monthly,
        x="Month",
        y="Average_Score",
        markers=True,
        title="Monthly Average Assessment Score",
        color_discrete_sequence=[PURPLE],
        category_orders={"Month": MONTH_ORDER}
    )

    fig.update_layout(
        yaxis_title="Average Score (%)",
        xaxis_title="Month",
        height=400
    )

    st.plotly_chart(
        fig,
        use_container_width=True
    )

else:
    st.info("No records match the selected filters.")


# ==========================================================
# 02. SPECIALIST PERFORMANCE
# ==========================================================

st.divider()
st.header("02. Specialist Performance")

st.markdown(
    """
    This section compares Enablement Specialist performance
    throughout 2026, including assessment results, reviewer
    coverage, certification, authority retention and PIP activity.
    """
)


# ----------------------------------------------------------
# MONTHLY SPECIALIST PERFORMANCE
# ----------------------------------------------------------

st.subheader("Monthly Specialist Performance")

specialist_monthly_view = base_df.copy()

if selected_month != "All Months":
    specialist_monthly_view = specialist_monthly_view[
        specialist_monthly_view["Month"] == selected_month
    ]

if not specialist_monthly_view.empty:

    monthly_performance = (
        specialist_monthly_view.groupby(
            [
                "Month_Number",
                "Month",
                "Enablement_Specialist",
                "Policy_Group"
            ],
            as_index=False
        )
        .agg(
            Reviewers_Monitored=("Reviewer", "nunique"),
            Average_Exam_Score=(
                "Monthly_Exam_Score_Percent",
                "mean"
            ),
            Basic_Certification_Rate=(
                "Certification_Status",
                lambda x: (
                    x.eq("Certified").mean() * 100
                )
            ),
            Initial_Authority_Rate=(
                "_Initial_Authority",
                lambda x: x.mean() * 100
            ),
            Active_Authority_Rate=(
                "_Current_Authority",
                lambda x: x.mean() * 100
            )
        )
        .sort_values("Month_Number")
    )

    fig = px.line(
        monthly_performance,
        x="Month",
        y="Average_Exam_Score",
        color="Enablement_Specialist",
        markers=True,
        color_discrete_sequence=SPECIALIST_COLOURS,
        hover_data=[
            "Policy_Group",
            "Reviewers_Monitored"
        ],
        title="Monthly Average Assessment Score by Specialist",
        category_orders={"Month": MONTH_ORDER}
    )

    fig.add_hline(
        y=90,
        line_dash="dash",
        line_color="#E07A5F",
        annotation_text="90% Performance Threshold"
    )

    fig.update_layout(
        yaxis_range=[70, 105],
        yaxis_title="Average Exam Score (%)",
        hovermode="x unified",
        height=480
    )

    st.plotly_chart(
        fig,
        use_container_width=True
    )

    st.dataframe(
        monthly_performance[
            [
                "Month",
                "Enablement_Specialist",
                "Policy_Group",
                "Reviewers_Monitored",
                "Average_Exam_Score",
                "Basic_Certification_Rate",
                "Initial_Authority_Rate",
                "Active_Authority_Rate"
            ]
        ].round(2),
        use_container_width=True,
        hide_index=True
    )

else:
    st.info("No monthly specialist records match the selected filters.")


# ----------------------------------------------------------
# ANNUAL SPECIALIST PERFORMANCE
# ----------------------------------------------------------

st.subheader("Annual Specialist Performance")

if not base_df.empty:

    latest_reviewer_status = (
        base_df.sort_values("Month_Number")
        .drop_duplicates("Reviewer", keep="last")
    )

    annual_performance = (
        base_df.groupby(
            ["Enablement_Specialist", "Policy_Group"],
            as_index=False
        )
        .agg(
            Reviewer_Months=("Reviewer", "size"),
            Average_Exam_Score=(
                "Monthly_Exam_Score_Percent",
                "mean"
            ),
            Total_PIP_Triggers=("_PIP_Trigger", "sum")
        )
    )

    annual_reviewer_counts = (
        latest_reviewer_status.groupby(
            "Enablement_Specialist"
        )
        .agg(
            Unique_Reviewers=("Reviewer", "nunique"),
            Basic_Certified_Reviewers=(
                "Certification_Status",
                lambda x: x.eq("Certified").sum()
            ),
            Initial_Authority_Reviewers=(
                "_Initial_Authority",
                "sum"
            ),
            Reviewers_With_Active_Authority=(
                "_Current_Authority",
                "sum"
            )
        )
        .reset_index()
    )

    annual_performance = annual_performance.merge(
        annual_reviewer_counts,
        on="Enablement_Specialist",
        how="left"
    )

    annual_performance = annual_performance.sort_values(
        "Average_Exam_Score",
        ascending=False
    )

    col1, col2 = st.columns(2)

    with col1:

        fig = px.bar(
            annual_performance,
            x="Enablement_Specialist",
            y="Average_Exam_Score",
            color="Enablement_Specialist",
            color_discrete_sequence=SPECIALIST_COLOURS,
            title="Annual Average Assessment Score"
        )

        fig.add_hline(
            y=90,
            line_dash="dash",
            line_color="#E07A5F"
        )

        fig.update_layout(
            showlegend=False,
            yaxis_title="Average Score (%)",
            xaxis_title="",
            height=400
        )

        st.plotly_chart(
            fig,
            use_container_width=True
        )

    with col2:

        fig = px.bar(
            annual_performance,
            x="Enablement_Specialist",
            y="Unique_Reviewers",
            color="Enablement_Specialist",
            color_discrete_sequence=SPECIALIST_COLOURS,
            title="Annual Reviewer Coverage"
        )

        fig.update_layout(
            showlegend=False,
            yaxis_title="Unique Reviewers",
            xaxis_title="",
            height=400
        )

        st.plotly_chart(
            fig,
            use_container_width=True
        )

    st.dataframe(
        annual_performance[
            [
                "Enablement_Specialist",
                "Policy_Group",
                "Unique_Reviewers",
                "Reviewer_Months",
                "Average_Exam_Score",
                "Basic_Certified_Reviewers",
                "Initial_Authority_Reviewers",
                "Reviewers_With_Active_Authority",
                "Total_PIP_Triggers"
            ]
        ].round(2),
        use_container_width=True,
        hide_index=True
    )

else:
    st.info("No annual specialist records match the selected filters.")


# ----------------------------------------------------------
# BASIC CERTIFICATION
# ----------------------------------------------------------

st.subheader("Basic Certification")

if not base_df.empty:

    certification_data = (
        latest_reviewer_status.groupby(
            "Enablement_Specialist"
        )
        .agg(
            Certified=(
                "Certification_Status",
                lambda x: x.eq("Certified").sum()
            ),
            Unique_Reviewers=("Reviewer", "nunique")
        )
        .reset_index()
    )

    certification_data["Not_Certified"] = (
        certification_data["Unique_Reviewers"]
        - certification_data["Certified"]
    ).clip(lower=0)

    certification_long = certification_data.melt(
        id_vars=["Enablement_Specialist"],
        value_vars=["Certified", "Not_Certified"],
        var_name="Certification_Status",
        value_name="Reviewer_Count"
    )

    certification_long["Certification_Status"] = (
        certification_long["Certification_Status"].replace({
            "Not_Certified": "Not Certified"
        })
    )

    fig = px.bar(
        certification_long,
        x="Enablement_Specialist",
        y="Reviewer_Count",
        color="Certification_Status",
        barmode="stack",
        color_discrete_map={
            "Certified": PURPLE,
            "Not Certified": LAVENDER
        },
        title="Basic Certification by Specialist"
    )

    fig.update_layout(
        height=420,
        xaxis_title="Specialist",
        yaxis_title="Number of Reviewers"
    )

    st.plotly_chart(
        fig,
        use_container_width=True
    )


# ----------------------------------------------------------
# ACTIVE AUTHORITY RETENTION
# ----------------------------------------------------------

st.subheader("Active Authority Retention")

if not base_df.empty:

    authority_data = (
        latest_reviewer_status.groupby(
            "Enablement_Specialist"
        )
        .agg(
            Unique_Reviewers=("Reviewer", "nunique"),
            Active_Authority_Reviewers=(
                "_Current_Authority",
                "sum"
            )
        )
        .reset_index()
    )

    authority_data["Authority_Retention_Rate"] = (
        authority_data["Active_Authority_Reviewers"]
        / authority_data["Unique_Reviewers"].replace(0, pd.NA)
        * 100
    ).fillna(0)

    fig = px.bar(
        authority_data,
        x="Enablement_Specialist",
        y="Authority_Retention_Rate",
        color="Enablement_Specialist",
        color_discrete_sequence=SPECIALIST_COLOURS,
        title="Active Authority Rate by Specialist"
    )

    fig.update_layout(
        showlegend=False,
        yaxis_title="Active Authority Rate (%)",
        xaxis_title="Specialist",
        yaxis_range=[0, 105],
        height=420
    )

    st.plotly_chart(
        fig,
        use_container_width=True
    )

    st.caption(
        "Calculated using each reviewer's latest recorded "
        "authority status in the selected dataset."
    )


# ----------------------------------------------------------
# PIP ACTIVITY
# ----------------------------------------------------------

st.subheader("Performance Improvement Plan (PIP) Activity")

pip_records = base_df[
    base_df["PIP_ID"].notna()
    & base_df["PIP_ID"].astype(str).str.strip().ne("")
].copy()

if selected_month != "All Months":
    pip_records = pip_records[
        pip_records["Month"] == selected_month
    ]

if not pip_records.empty:

    pip_records = pip_records.sort_values("Month_Number")

    pip_cases = (
        pip_records.drop_duplicates(
            "PIP_ID",
            keep="first"
        )
        [
            [
                "PIP_ID",
                "Reviewer",
                "Enablement_Specialist",
                "Policy_Group",
                "Month",
                "PIP_Pending"
            ]
        ]
        .copy()
    )

    pip_cases = pip_cases.rename(
        columns={
            "Month": "PIP_Recorded_Month"
        }
    )

    pip_summary = (
        pip_cases.groupby("Enablement_Specialist")
        .agg(
            Total_PIP_Cases=("PIP_ID", "nunique"),
            Pending_Cases=("PIP_Pending", "sum")
        )
        .reset_index()
    )

    pip_summary["Not_Marked_Pending"] = (
        pip_summary["Total_PIP_Cases"]
        - pip_summary["Pending_Cases"]
    ).clip(lower=0)

    pip_long = pip_summary.melt(
        id_vars=["Enablement_Specialist"],
        value_vars=[
            "Pending_Cases",
            "Not_Marked_Pending"
        ],
        var_name="PIP_Status",
        value_name="Number_of_Cases"
    )

    pip_long["PIP_Status"] = pip_long["PIP_Status"].replace({
        "Pending_Cases": "Pending",
        "Not_Marked_Pending": "Not Marked Pending"
    })

    fig = px.bar(
        pip_long,
        x="Enablement_Specialist",
        y="Number_of_Cases",
        color="PIP_Status",
        barmode="stack",
        color_discrete_map={
            "Pending": PERIWINKLE,
            "Not Marked Pending": "#E07A5F"
        },
        title="PIP Cases by Specialist"
    )

    fig.update_layout(
        height=420,
        xaxis_title="Specialist",
        yaxis_title="Number of PIP Cases"
    )

    st.plotly_chart(
        fig,
        use_container_width=True
    )

    st.dataframe(
        pip_summary,
        use_container_width=True,
        hide_index=True
    )

else:
    st.info("No PIP records match the selected filters.")


# ----------------------------------------------------------
# PIP CASE DETAILS
# ----------------------------------------------------------

st.subheader("PIP Case Details")

if not pip_records.empty:

    pip_columns = [
        "PIP_ID",
        "Reviewer",
        "Enablement_Specialist",
        "Policy_Group",
        "Month",
        "PIP_Trigger",
        "PIP_Pending"
    ]

    st.dataframe(
        pip_records[
            pip_columns
        ].drop_duplicates("PIP_ID"),
        use_container_width=True,
        hide_index=True
    )

else:
    st.info("No PIP case details match the selected filters.")


# ==========================================================
# FOOTER
# ==========================================================

st.divider()

st.caption(
    "2026 Training Effectiveness Dashboard | "
    "Source: Synthetic reviewer-month dataset | "
    "Portfolio project"
)

