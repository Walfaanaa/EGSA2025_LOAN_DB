import io
from datetime import date
from zoneinfo import ZoneInfo

import mysql.connector
import pandas as pd
import streamlit as st


# ============================================================
# PAGE CONFIGURATION
# ============================================================
st.set_page_config(
    page_title="EGSA2025 | Short-Term Loan Dashboard",
    page_icon="💰",
    layout="wide",
)

st.title("💰 EGSA2025 Short-Term Loan Portfolio")
st.caption("Live loan portfolio reporting | TiDB Cloud")


# ============================================================
# DATABASE CONFIGURATION
# USE THE SAME SECRETS AS THE REGISTRATION APPLICATION
# ============================================================
DB_NAME = st.secrets["DB_NAME"]
DB_TABLE = st.secrets["DB_TABLE"]

LOAN_LEVELS = {
    "level_1": {"amount": 5000, "rate": 5, "term": 15},
    "level_2": {"amount": 10000, "rate": 8, "term": 30},
    "level_3": {"amount": 15000, "rate": 10, "term": 45},
    "level_4": {"amount": 25000, "rate": 15, "term": 60},
    "level_5": {"amount": 50000, "rate": 25, "term": 90},
    "level_6": {"amount": 100000, "rate": 15, "term": 180},
    "level_7": {"amount": 150000, "rate": 15, "term": 270},
    "level_8": {"amount": 200000, "rate": 15, "term": 3600},
}


# ============================================================
# DATABASE CONNECTION
# ============================================================
def get_connection():

    connection_args = {
        "host": st.secrets["DB_HOST"],
        "port": int(st.secrets.get("DB_PORT", 4000)),
        "user": st.secrets["DB_USER"],
        "password": st.secrets["DB_PASSWORD"],
        "database": DB_NAME,
        "connection_timeout": 30,
        "autocommit": True,
    }

    ca_path = st.secrets.get("DB_SSL_CA")

    if ca_path:

        from pathlib import Path

        if not Path(ca_path).is_file():
            raise FileNotFoundError(
                f"TiDB CA certificate not found: {ca_path}"
            )

        connection_args.update({
            "ssl_ca": ca_path,
            "ssl_verify_cert": True,
            "ssl_verify_identity": True,
        })

    return mysql.connector.connect(**connection_args)


# ============================================================
# LOAD LIVE DATA DIRECTLY FROM TIDB
# NO STREAMLIT DATA CACHE
# ============================================================
def load_loan_data():

    query = f"""
        SELECT
            loan_id,
            business_date,
            id,
            loan_type,
            disbursed_amount,
            interest_rate,
            interest_amount,
            collection_amount,
            from_account,
            to_account,
            due_date,
            phone_no,
            status
        FROM `{DB_NAME}`.`{DB_TABLE}`
        ORDER BY loan_id DESC
    """

    connection = get_connection()
    cursor = None

    try:

        cursor = connection.cursor()

        cursor.execute(query)

        rows = cursor.fetchall()

        columns = [
            column[0]
            for column in cursor.description
        ]

        return pd.DataFrame(
            rows,
            columns=columns
        )

    finally:

        if cursor is not None:
            cursor.close()

        connection.close()


# ============================================================
# DATA PREPARATION
# ============================================================
def prepare_data(raw_df):

    df = raw_df.copy()

    # --------------------------------------------------------
    # NUMERIC CONVERSION
    # --------------------------------------------------------
    numeric_columns = [
        "loan_id",
        "id",
        "disbursed_amount",
        "interest_rate",
        "interest_amount",
        "collection_amount",
    ]

    for column in numeric_columns:

        df[column] = pd.to_numeric(
            df[column],
            errors="coerce",
        )

    # Keep account numbers and phone numbers as text.
    # They are identifiers, not numeric measurements.
    for column in [
        "from_account",
        "to_account",
        "phone_no",
    ]:

        df[column] = (
            df[column]
            .fillna("")
            .astype(str)
            .str.strip()
        )

    # --------------------------------------------------------
    # DATE CONVERSION
    # --------------------------------------------------------
    df["business_date_parsed"] = pd.to_datetime(
        df["business_date"],
        format="mixed",
        dayfirst=False,
        errors="coerce",
    )

    df["due_date_parsed"] = pd.to_datetime(
        df["due_date"],
        format="mixed",
        dayfirst=False,
        errors="coerce",
    )

    # --------------------------------------------------------
    # LOAN TYPE NORMALIZATION
    # --------------------------------------------------------
    df["loan_type"] = (
        df["loan_type"]
        .fillna("Unspecified")
        .astype(str)
        .str.strip()
        .str.lower()
        .str.replace("-", "_", regex=False)
        .str.replace(" ", "_", regex=False)
    )

    # --------------------------------------------------------
    # STATUS NORMALIZATION
    # --------------------------------------------------------
    df["status"] = (
        df["status"]
        .fillna("Unspecified")
        .astype(str)
        .str.strip()
    )

    df["status_key"] = (
        df["status"]
        .str.casefold()
    )

    # Expected repayment, not actual cash collected.
    df["expected_repayment"] = df["collection_amount"]

    return df


# ============================================================
# FORMATTING
# ============================================================
def format_money(value):

    if pd.isna(value):
        value = 0

    return f"{value:,.2f}"


# ============================================================
# EXCEL EXPORT
# ============================================================
def make_excel_report(dataframe):

    output = io.BytesIO()

    export_columns = [
        "loan_id",
        "business_date",
        "id",
        "loan_type",
        "disbursed_amount",
        "interest_rate",
        "interest_amount",
        "collection_amount",
        "from_account",
        "to_account",
        "due_date",
        "phone_no",
        "status",
    ]

    with pd.ExcelWriter(
        output,
        engine="openpyxl",
    ) as writer:

        dataframe[export_columns].to_excel(
            writer,
            index=False,
            sheet_name="Loan Details",
        )

    output.seek(0)

    return output.getvalue()


# ============================================================
# ETHIOPIA LOCAL DATE
# ============================================================
def get_local_date():

    try:

        return pd.Timestamp.now(
            tz=ZoneInfo("Africa/Addis_Ababa")
        ).date()

    except Exception:

        return date.today()


# ============================================================
# LOAN LEVEL SUMMARY
# ALWAYS DISPLAY ALL SIX LOAN LEVELS
# ============================================================
def get_loan_level_summary(dataframe):

    summary = (
        dataframe.groupby("loan_type")
        .agg(
            Loan_Count=("loan_id", "nunique"),
            Principal_Disbursed=("disbursed_amount", "sum"),
            Expected_Interest=("interest_amount", "sum"),
            Expected_Repayment=("expected_repayment", "sum"),
        )
    )

    # Include every configured level, even if no loan exists.
    summary = summary.reindex(
        list(LOAN_LEVELS.keys()),
        fill_value=0
    )

    summary.index.name = "Loan Level"

    summary["Loan_Count"] = (
        summary["Loan_Count"].fillna(0).astype(int)
    )

    summary = summary.reset_index()

    summary["Expected_Amount"] = summary["Loan Level"].map(
        lambda level: LOAN_LEVELS[level]["amount"]
    )

    summary["Interest_Rate"] = summary["Loan Level"].map(
        lambda level: LOAN_LEVELS[level]["rate"]
    )

    summary["Loan_Term_Days"] = summary["Loan Level"].map(
        lambda level: LOAN_LEVELS[level]["term"]
    )

    return summary[
        [
            "Loan Level",
            "Loan_Count",
            "Expected_Amount",
            "Interest_Rate",
            "Loan_Term_Days",
            "Principal_Disbursed",
            "Expected_Interest",
            "Expected_Repayment",
        ]
    ]


# ============================================================
# MAIN DASHBOARD
# ============================================================
try:

    # --------------------------------------------------------
    # LIVE DATABASE LOAD
    # --------------------------------------------------------
    with st.spinner(
        "Connecting to TiDB Cloud and loading live loan records..."
    ):

        raw_data = load_loan_data()

    if raw_data.empty:

        st.warning(
            "No loan records were found in the connected database table."
        )

        st.info(
            f"Database: {DB_NAME} | Table: {DB_TABLE}"
        )

        st.stop()

    df = prepare_data(raw_data)

    today = get_local_date()

    # ========================================================
    # DATABASE VALIDATION
    # ========================================================
    with st.expander(
        "🔍 Database Connection & Data Validation"
    ):

        st.write("Connected Database:", DB_NAME)

        st.write("Connected Table:", DB_TABLE)

        st.metric(
            "Total Database Records",
            f"{len(df):,}"
        )

        st.subheader("Loan Type Distribution")

        loan_type_check = (
            df.groupby("loan_type", dropna=False)
            .agg(
                Loan_Count=("loan_id", "nunique"),
                Principal=("disbursed_amount", "sum"),
            )
            .reset_index()
        )

        st.dataframe(
            loan_type_check,
            use_container_width=True,
            hide_index=True,
        )

        st.subheader("Latest 10 Database Records")

        st.dataframe(
            df.head(10),
            use_container_width=True,
            hide_index=True,
        )

    # ========================================================
    # SIDEBAR FILTERS
    # ========================================================
    st.sidebar.title("🔎 Report Filters")

    st.sidebar.caption(
        f"Reporting date: {today.strftime('%d-%b-%Y')}"
    )

    st.sidebar.caption(
        f"Database: {DB_NAME}"
    )

    st.sidebar.caption(
        f"Table: {DB_TABLE}"
    )

    # --------------------------------------------------------
    # LOAN TYPE FILTER
    # --------------------------------------------------------
    loan_type_options = list(LOAN_LEVELS.keys())

    available_loan_types = sorted(
        df["loan_type"].unique().tolist()
    )

    selected_loan_types = st.sidebar.multiselect(
        "Loan Type",
        options=loan_type_options,
        default=[
            level for level in loan_type_options
            if level in available_loan_types
        ],
    )

    # Allow other unexpected database values to be visible.
    other_types = [
        value for value in available_loan_types
        if value not in loan_type_options
    ]

    if other_types:

        st.sidebar.caption(
            "Other database loan types: "
            + ", ".join(other_types)
        )

    # --------------------------------------------------------
    # STATUS FILTER
    # --------------------------------------------------------
    status_options = sorted(
        df["status"].dropna().unique().tolist()
    )

    selected_statuses = st.sidebar.multiselect(
        "Loan Status",
        options=status_options,
        default=status_options,
    )

    # --------------------------------------------------------
    # MEMBER SEARCH
    # --------------------------------------------------------
    member_search = st.sidebar.text_input(
        "Search Member ID",
        placeholder="Enter member ID",
    )

    # --------------------------------------------------------
    # APPLY FILTERS
    # --------------------------------------------------------
    filtered = df[
        df["loan_type"].isin(selected_loan_types)
        & df["status"].isin(selected_statuses)
    ].copy()

    if member_search.strip():

        filtered = filtered[
            filtered["id"]
            .astype("Int64")
            .astype(str)
            .str.contains(
                member_search.strip(),
                case=False,
                na=False,
            )
        ]

    # --------------------------------------------------------
    # BUSINESS DATE FILTER
    # --------------------------------------------------------
    business_dates = df["business_date_parsed"].dropna()

    if not business_dates.empty:

        min_date = business_dates.min().date()

        max_date = business_dates.max().date()

        selected_date_range = st.sidebar.date_input(
            "Business Date Range",
            value=(min_date, max_date),
            min_value=min_date,
            max_value=max_date,
        )

        if (
            isinstance(selected_date_range, (tuple, list))
            and len(selected_date_range) == 2
        ):

            start_date, end_date = selected_date_range

            filtered = filtered[
                filtered["business_date_parsed"].dt.date.between(
                    start_date,
                    end_date,
                )
            ]

    if filtered.empty:

        st.warning(
            "No records match the selected filters. "
            "Please change your filter selections."
        )

        st.stop()

    # ========================================================
    # DUE DATE MONITORING
    # ========================================================
    completed_mask = filtered["status_key"].eq("completed")

    filtered["days_to_due"] = (
        filtered["due_date_parsed"].dt.date - today
    ).apply(
        lambda value: value.days
        if pd.notna(value)
        else None
    )

    filtered["due_monitoring"] = "Date unavailable"

    filtered.loc[
        completed_mask,
        "due_monitoring",
    ] = "Completed"

    active_mask = (
        ~completed_mask
        & filtered["due_date_parsed"].notna()
    )

    filtered.loc[
        active_mask & (filtered["days_to_due"] < 0),
        "due_monitoring",
    ] = "Overdue"

    filtered.loc[
        active_mask
        & filtered["days_to_due"].between(0, 30),
        "due_monitoring",
    ] = "Due within 30 days"

    filtered.loc[
        active_mask & (filtered["days_to_due"] > 30),
        "due_monitoring",
    ] = "Not yet due"

    # ========================================================
    # PORTFOLIO SUMMARY
    # ========================================================
    st.header("📊 Portfolio Summary")

    total_loans = int(
        filtered["loan_id"].nunique()
    )

    total_members = int(
        filtered["id"].nunique()
    )

    total_disbursed = filtered[
        "disbursed_amount"
    ].sum()

    total_interest = filtered[
        "interest_amount"
    ].sum()

    expected_repayment = filtered[
        "expected_repayment"
    ].sum()

    completed_count = int(
        completed_mask.sum()
    )

    in_progress_count = int(
        filtered["status_key"].eq("in progress").sum()
    )

    overdue_count = int(
        filtered["due_monitoring"].eq("Overdue").sum()
    )

    k1, k2, k3, k4 = st.columns(4)

    k1.metric(
        "Total Loans",
        f"{total_loans:,}",
    )

    k2.metric(
        "Unique Members",
        f"{total_members:,}",
    )

    k3.metric(
        "Principal Disbursed",
        format_money(total_disbursed),
    )

    k4.metric(
        "Expected Repayment",
        format_money(expected_repayment),
    )

    k5, k6, k7, k8 = st.columns(4)

    k5.metric(
        "Expected Interest",
        format_money(total_interest),
    )

    k6.metric(
        "Completed Loans",
        f"{completed_count:,}",
    )

    k7.metric(
        "In-Progress Loans",
        f"{in_progress_count:,}",
    )

    k8.metric(
        "Overdue Loans",
        f"{overdue_count:,}",
    )

    st.info(
        "Reporting note: Expected repayment is based on the "
        "collection_amount column. Actual collections and outstanding "
        "balances require verified payment transaction records."
    )

    st.divider()

    # ========================================================
    # LOAN LEVEL ANALYSIS
    # ========================================================
    st.header("💰 Loan Level Analysis")

    level_summary = get_loan_level_summary(filtered)

    st.dataframe(
        level_summary,
        use_container_width=True,
        hide_index=True,
    )

    st.subheader("Principal Disbursed by Loan Level")

    level_chart = (
        level_summary.set_index("Loan Level")[
            ["Principal_Disbursed"]
        ]
    )

    st.bar_chart(level_chart)

    st.divider()

    # ========================================================
    # LOAN STATUS AND LOAN TYPE ANALYSIS
    # ========================================================
    st.header("📈 Loan Portfolio Analysis")

    left, right = st.columns(2)

    with left:

        st.subheader("Loans by Status")

        status_summary = (
            filtered.groupby("status")
            .agg(
                Loan_Count=("loan_id", "nunique")
            )
            .sort_values(
                "Loan_Count",
                ascending=False,
            )
        )

        st.bar_chart(status_summary)

    with right:

        st.subheader("Principal by Loan Type")

        type_chart = (
            filtered.groupby("loan_type")
            .agg(
                Principal=("disbursed_amount", "sum")
            )
            .sort_values(
                "Principal",
                ascending=False,
            )
        )

        st.bar_chart(type_chart)

    # ========================================================
    # LOAN TYPE SUMMARY
    # ========================================================
    st.subheader("Loan Type Summary")

    type_summary = (
        filtered.groupby("loan_type")
        .agg(
            Loan_Count=("loan_id", "nunique"),
            Principal_Disbursed=("disbursed_amount", "sum"),
            Expected_Interest=("interest_amount", "sum"),
            Expected_Repayment=("expected_repayment", "sum"),
        )
        .reset_index()
        .sort_values(
            "Principal_Disbursed",
            ascending=False,
        )
    )

    st.dataframe(
        type_summary,
        use_container_width=True,
        hide_index=True,
    )

    # ========================================================
    # MONTHLY DISBURSEMENT ANALYSIS
    # ========================================================
    st.header("📅 Monthly Disbursement Trend")

    monthly_data = filtered.dropna(
        subset=["business_date_parsed"]
    ).copy()

    if not monthly_data.empty:

        monthly_data["Month"] = (
            monthly_data["business_date_parsed"]
            .dt.to_period("M")
            .astype(str)
        )

        monthly_summary = (
            monthly_data.groupby("Month")
            .agg(
                Principal_Disbursed=(
                    "disbursed_amount",
                    "sum",
                ),
                Expected_Interest=(
                    "interest_amount",
                    "sum",
                ),
                Expected_Repayment=(
                    "expected_repayment",
                    "sum",
                ),
                Loan_Count=(
                    "loan_id",
                    "nunique",
                ),
            )
            .sort_index()
        )

        st.line_chart(
            monthly_summary[
                [
                    "Principal_Disbursed",
                    "Expected_Repayment",
                ]
            ]
        )

        st.subheader("Monthly Summary Details")

        st.dataframe(
            monthly_summary.reset_index(),
            use_container_width=True,
            hide_index=True,
        )

    else:

        st.info(
            "No valid business dates are available for monthly analysis."
        )

    # ========================================================
    # DUE DATE MONITORING
    # ========================================================
    st.header("⏰ Due-Date Monitoring")

    due_summary = (
        filtered.groupby("due_monitoring")
        .agg(
            Loan_Count=("loan_id", "nunique")
        )
        .sort_values(
            "Loan_Count",
            ascending=False,
        )
    )

    st.dataframe(
        due_summary.reset_index(),
        use_container_width=True,
        hide_index=True,
    )

    due_records = filtered[
        filtered["due_monitoring"].isin(
            [
                "Overdue",
                "Due within 30 days",
            ]
        )
    ].copy()

    if not due_records.empty:

        st.subheader("Overdue and Upcoming Loans")

        due_display = due_records[
            [
                "loan_id",
                "id",
                "loan_type",
                "disbursed_amount",
                "expected_repayment",
                "due_date",
                "status",
                "due_monitoring",
                "days_to_due",
            ]
        ].copy()

        st.dataframe(
            due_display,
            use_container_width=True,
            hide_index=True,
        )

    else:

        st.success(
            "No overdue or upcoming loans were found "
            "for the selected filters."
        )

    # ========================================================
    # MEMBER-LEVEL ANALYSIS
    # ========================================================
    st.header("👥 Member-Level Loan Summary")

    member_summary = (
        filtered.groupby("id", dropna=False)
        .agg(
            Loan_Count=("loan_id", "nunique"),
            Principal_Disbursed=("disbursed_amount", "sum"),
            Expected_Interest=("interest_amount", "sum"),
            Expected_Repayment=("expected_repayment", "sum"),
        )
        .reset_index()
        .sort_values(
            "Principal_Disbursed",
            ascending=False,
        )
    )

    st.dataframe(
        member_summary,
        use_container_width=True,
        hide_index=True,
    )

    # ========================================================
    # DETAILED LOAN RECORDS
    # ========================================================
    st.header("📋 Detailed Loan Records")

    display_columns = [
        "loan_id",
        "business_date",
        "id",
        "loan_type",
        "disbursed_amount",
        "interest_rate",
        "interest_amount",
        "collection_amount",
        "from_account",
        "to_account",
        "due_date",
        "phone_no",
        "status",
    ]

    st.dataframe(
        filtered[display_columns],
        use_container_width=True,
        hide_index=True,
    )

    # ========================================================
    # REPORT DOWNLOADS
    # ========================================================
    st.header("📥 Download Reports")

    csv_data = filtered[
        display_columns
    ].to_csv(
        index=False
    ).encode("utf-8-sig")

    excel_data = make_excel_report(filtered)

    download_col1, download_col2 = st.columns(2)

    with download_col1:

        st.download_button(
            label="⬇️ Download CSV Report",
            data=csv_data,
            file_name="EGSA2025_Short_Term_Loan_Report.csv",
            mime="text/csv",
            use_container_width=True,
        )

    with download_col2:

        st.download_button(
            label="⬇️ Download Excel Report",
            data=excel_data,
            file_name="EGSA2025_Short_Term_Loan_Report.xlsx",
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
            use_container_width=True,
        )

    # ========================================================
    # REFRESH DASHBOARD
    # ========================================================
    st.divider()

    refresh_col, info_col = st.columns([1, 3])

    with refresh_col:

        if st.button(
            "🔄 Refresh Dashboard",
            use_container_width=True,
        ):

            st.rerun()

    with info_col:

        st.caption(
            f"Live database records: {len(df):,} | "
            f"Records displayed after filters: {len(filtered):,} | "
            "Database caching: Disabled"
        )


# ============================================================
# ERROR HANDLING
# ============================================================
except KeyError as error:

    st.error(
        f"Missing Streamlit secret: {error}. "
        "Please verify your database secrets."
    )

except mysql.connector.Error as error:

    st.error(
        f"TiDB database connection/query error: {error}"
    )

except Exception as error:

    st.error(
        f"Dashboard error: {error}"
    )
