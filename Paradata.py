import streamlit as st
import pandas as pd
import base64
import io
import html
from pathlib import Path
from datetime import date
from textwrap import dedent
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter


# 1. Page setup

BASE_DIR = Path(__file__).resolve().parent

LOGO_PATH = BASE_DIR / "mospi_logo.jpeg"
logo_base64 = ""

if LOGO_PATH.exists():
    with open(LOGO_PATH, "rb") as logo_file:
        logo_base64 = base64.b64encode(
            logo_file.read()
        ).decode("utf-8")


st.set_page_config(
    page_title="MOSPI Monitoring Dashboard",
    layout="wide"
)

# 2. Custom dashboard styling

st.markdown("""
<style>
    .stApp {
        background-color: #F4F7FC;
    }

    [data-testid="stSidebar"] {
        background-color: #E8EFF9;
    }

    .main-header {
        background: linear-gradient(110deg, #17365D, #176B87);
        color: white;
        padding: 22px 28px;
        border-radius: 14px;
        margin-bottom: 22px;
        display: flex;
        align-items: center;
        gap: 24px;
        box-shadow: 0 4px 12px rgba(23, 54, 93, 0.15);
    }

    .main-header img {
        width: 90px;
        max-height: 90px;
        object-fit: contain;
        background: white;
        border-radius: 8px;
        padding: 5px;
    }

    .mospi-name {
        font-size: 27px;
        font-weight: 700;
    }

    .dashboard-name {
        font-size: 19px;
        margin-top: 6px;
    }

    .subtitle {
        font-size: 12px;
        margin-top: 7px;
        opacity: 0.85;
    }

    div[data-testid="stMetric"] {
        background: white;
        border: 1px solid #D9E4F2;
        padding: 16px;
        border-radius: 12px;
        box-shadow: 0 2px 6px rgba(23, 54, 93, 0.05);
    }

    div[data-testid="stTabs"] button {
        font-weight: 600;
    }
</style>
""", unsafe_allow_html=True)



# 3. Read CSV once and cache the result
@st.cache_data
def read_csv_file(file_bytes):
    return pd.read_csv(
        io.BytesIO(file_bytes),
        sep=None,
        engine="python",
        encoding="utf-8-sig"
    )


# 4. Sidebar inputs
with st.sidebar:
    st.header("Survey Configuration")

    survey_name = st.text_input(
        "Survey Name",
        placeholder="Enter survey name"
    )

    uploaded_file = st.file_uploader(
        "Upload Survey CSV",
        type=["csv"]
    )
    sro_reference_file = st.file_uploader(
    "Upload RO/SRO Reference Excel",
    type=["xlsx", "xls"]
    )

    zo_scrutiny_file = st.file_uploader(
        "Upload ZO Scrutiny Excel",
        type=["xlsx", "xls"],
        key="zo_scrutiny_upload"
    )

    analysis_type = st.selectbox(
    "Analysis Type",
    ["Quarterly", "Half-Yearly", "Yearly"]
    )
    # Number of months for expected completion
    if analysis_type == "Quarterly":
        max_months = 3
    elif analysis_type == "Half-Yearly":
        max_months = 6
    else:
        max_months = 12
    month_number = st.number_input(
        "Months for Expected Completion",
        min_value=1,
        max_value=max_months,
        value=1,
        step=1
        )
    sub_round = st.number_input("Sub Round",min_value=1,value=3,step=1)

    reference_date = st.date_input(
        "Reference Date",
        value=date.today()
    )

    submission_days = st.number_input(
        "Days Allowed for Submission",
        min_value=1,
        value=7
    )

    refer_back_days = st.number_input(
        "Days Allowed for Refer-Back",
        min_value=1,
        value=4
    )


# 5. Load the uploaded CSV only once
data = None

if uploaded_file is not None:
    try:
        data = read_csv_file(uploaded_file.getvalue())

        # Remove extra spaces from column names
        data.columns = data.columns.astype(str).str.strip()

    except Exception as e:
        st.error(f"Could not read the CSV file: {e}")

# 5A. Load SRO reference Excel

sro_reference = {}

if sro_reference_file is not None:
    try:
        sro_ref_df = pd.read_excel(sro_reference_file)

        sro_ref_df.columns = (
            sro_ref_df.columns.astype(str).str.strip()
        )

        required_columns = {"SRO", "Abbreviation"}

        if not required_columns.issubset(sro_ref_df.columns):
            st.error(
                "Reference Excel must contain columns named "
                "'SRO' and 'Abbreviation'."
            )
        else:
            sro_ref_df = sro_ref_df.dropna(
                subset=["SRO", "Abbreviation"]
            )

            sro_ref_df["SRO"] = (
                sro_ref_df["SRO"].astype(str).str.strip()
            )

            sro_ref_df["Abbreviation"] = (
                sro_ref_df["Abbreviation"]
                .astype(str)
                .str.strip()
                .str.upper()
            )

            sro_reference = dict(
                zip(
                    sro_ref_df["Abbreviation"],
                    sro_ref_df["SRO"]
                )
            )

    except Exception as e:
        st.error(f"Could not read SRO reference Excel: {e}")
# 5B. SRO name conversion function

def normalize_sro(value):
    if pd.isna(value):
        return None

    return str(value).strip().upper()


def get_sro_full_name(value):

    if pd.isna(value):
        return value

    abbreviation = normalize_sro(value)

    # First check the uploaded Excel reference
    if abbreviation in sro_reference:
        return sro_reference[abbreviation]

    # Then check user-provided clarifications
    clarifications = st.session_state.get(
        "sro_user_clarifications", {}
    )

    if abbreviation in clarifications:
        return clarifications[abbreviation]

    # If neither matches, retain original abbreviation
    return str(value).strip()


def apply_sro_display_names(table_data):

    table_data = table_data.copy()

    if "Sro" in table_data.columns:
        table_data["Sro"] = (
            table_data["Sro"].apply(get_sro_full_name)
        )

    return table_data

# =====================================================
# 5C. LOAD ZO SCRUTINY EXCEL
# =====================================================

zo_scrutiny_data = None

if zo_scrutiny_file is not None:
    try:
        zo_scrutiny_data = pd.read_excel(zo_scrutiny_file)

        zo_scrutiny_data.columns = (
            zo_scrutiny_data.columns.astype(str).str.strip()
        )

        required_zo_columns = [
            "RO",
            "SRO",
            "Total grading alloted at ZO during scrutiny"
        ]

        missing_columns = [
            col for col in required_zo_columns
            if col not in zo_scrutiny_data.columns
        ]

        if missing_columns:
            st.error(
                "ZO Scrutiny Excel is missing columns: "
                + ", ".join(missing_columns)
            )
            zo_scrutiny_data = None

        else:
            zo_scrutiny_data = zo_scrutiny_data[
                required_zo_columns
            ].copy()

            zo_scrutiny_data["RO"] = (
                zo_scrutiny_data["RO"].astype("string").str.strip()
            )
            zo_scrutiny_data["SRO"] = (
                zo_scrutiny_data["SRO"].astype("string").str.strip()
            )

            grading_col = (
                "Total grading alloted at ZO during scrutiny"
            )

            zo_scrutiny_data[grading_col] = pd.to_numeric(
                zo_scrutiny_data[grading_col],
                errors="coerce"
            )

            zo_scrutiny_data = zo_scrutiny_data.dropna(
                subset=["RO", "SRO", grading_col]
            ).copy()

            max_grading = zo_scrutiny_data[grading_col].max()

            zo_scrutiny_data["ZO scrutiny percentile"] = (
                (
                    zo_scrutiny_data[grading_col]
                    .div(max_grading)
                    .mul(100)
                    .round(2)
                )
                if max_grading > 0
                else 0.0
            )

            zo_scrutiny_data.insert(
                0, "Sl. No.", range(1, len(zo_scrutiny_data) + 1)
            )

    except Exception as e:
        st.error(f"Could not read ZO Scrutiny Excel: {e}")
        zo_scrutiny_data = None


# 6. Detect quarters and filter the dataset

available_quarters = []
selected_quarters = []
filtered_data = None

if data is not None:

    if "Quater" in data.columns:

        quarter_map = {
            "1": "Q1", "Q1": "Q1",
            "2": "Q2", "Q2": "Q2",
            "3": "Q3", "Q3": "Q3",
            "4": "Q4", "Q4": "Q4"
        }

        quarter_values = (
            data["Quater"]
            .astype("string")
            .str.strip()
            .str.upper()
            .map(lambda q: quarter_map.get(q, q))
        )

        quarter_order = ["Q1", "Q2", "Q3", "Q4"]

        available_quarters = [
            q for q in quarter_order
            if q in quarter_values.dropna().unique()
        ]

        if available_quarters:

            with st.sidebar:

                if analysis_type == "Quarterly":

                    selected_quarter = st.selectbox(
                        "Select Quarter",
                        options=available_quarters,
                        key="selected_quarter"
                    )

                    selected_quarters = [selected_quarter]

                elif analysis_type == "Half-Yearly":

                    if len(available_quarters) < 2:
                        st.warning("At least two quarters must be available.")
                        st.stop()

                    selected_quarters = st.multiselect(
                        "Select Exactly Two Quarters",
                        options=available_quarters,
                        default=available_quarters[:2],
                        max_selections=2,
                        key="selected_quarters"
                    )

                    if len(selected_quarters) != 2:
                        st.warning("Please select exactly two quarters.")
                        st.stop()

                elif analysis_type == "Yearly":

                    if len(available_quarters) < 4:
                        st.warning("All four quarters must be available for yearly analysis.")
                        st.stop()

                    selected_quarters = ["Q1", "Q2", "Q3", "Q4"]

                    st.multiselect(
                        "Select Quarters",
                        options=available_quarters,
                        default=selected_quarters,
                        disabled=True,
                        key="yearly_quarters"
                    )

            filtered_data = data.loc[
                quarter_values.isin(selected_quarters)
            ].copy()

        else:
            st.warning("No valid quarters found in the CSV.")

    else:
        st.error("The CSV does not contain a 'Quater' column.")


# Download button placeholder — after quarter selection
download_placeholder = st.sidebar.empty()

# 8. Dynamic dashboard title
if survey_name.strip():
    dashboard_title = (
        f"{html.escape(survey_name.strip())}"
    )
else:
    dashboard_title = "Survey Monitoring Dashboard"



# 9. Display the blue header
logo_data = (
    f'<img src="data:image/jpeg;base64,{logo_base64}" '
    'alt="MOSPI Logo" style="height:70px; width:auto; '
    'object-fit:contain; margin-right:20px;">'
    if logo_base64 else ""
)

header_html = dedent(f"""
<div class="main-header">
    {logo_data}
    <div>
        <div class="mospi-name">Ministry of Statstics and Programner Implementation</div>
        <div class="dashboard-name">{dashboard_title}</div>
        <div class="subtitle">
            Para-Data Monitoring Dashboard
        </div>
    </div>
</div>
""").strip()

st.markdown(header_html, unsafe_allow_html=True)

# Dynamic column names based on the survey's configured time limits

submission_pending_col = (
    f"Total number of FSUs pending with RO for more than {submission_days} days"
)

refer_back_pending_col = (
    f"Total number of refer-back FSUs pending with RO for more than {refer_back_days} days"
)

# Common percentile colour coding for all tabs

def color_percentile(value):

    if pd.isna(value):
        return ""

    if value <= 50.49:
        return "background-color: #8B0000; color: white;"

    elif value <= 80.49:
        return "background-color: #E65A2E; color: white;"

    elif value <= 90.49:
        return "background-color: #FFB000; color: black;"

    else:
        return "background-color: #006400; color: white;"


# Common percentile legend for all tabs

def render_percentile_legend():

    st.markdown("**Percentile Legend**")

    legend_html = dedent("""
<div style="display:flex; flex-wrap:wrap; gap:20px; margin:8px 0 16px 0; align-items:center;">

    <div style="display:flex; align-items:center; gap:7px;">
        <span style="background:#006400; width:18px; height:18px; display:inline-block; border:1px solid #777; border-radius:3px;"></span>
        <span><b>91–100</b> – Outstanding</span>
    </div>

    <div style="display:flex; align-items:center; gap:7px;">
        <span style="background:#FFB000; width:18px; height:18px; display:inline-block; border:1px solid #777; border-radius:3px;"></span>
        <span><b>81–90</b> – Good</span>
    </div>

    <div style="display:flex; align-items:center; gap:7px;">
        <span style="background:#E65A2E; width:18px; height:18px; display:inline-block; border:1px solid #777; border-radius:3px;"></span>
        <span><b>51–80</b> – Average</span>
    </div>

    <div style="display:flex; align-items:center; gap:7px;">
        <span style="background:#8B0000; width:18px; height:18px; display:inline-block; border:1px solid #777; border-radius:3px;"></span>
        <span><b>0–50</b> – Require attention</span>
    </div>

</div>
""").strip()



    st.html(legend_html)


tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
    "📊 Dataset Overview",
    "📋 Field Work Completion",
    f"⏳ FSUs Pending with RO for more than {submission_days} days",
    f"↩️ Referred Back FSUs Pending with RO for more than {refer_back_days} days",
    "📅 Uniformity in Month-wise Field Work Submission to DS",
    "🔍 ZO Scrutiny"
])

# TAB 1: Dataset Overview
with tab1:
    st.subheader("Dataset Overview")

    if filtered_data is not None:

        col1, col2, col3 = st.columns(3)

        col1.metric(
            "Records in Selected Quarter",
            f"{len(filtered_data):,}"
        )

        col2.metric(
            "Total Variables",
            f"{len(filtered_data.columns):,}"
        )

        col3.metric(
            "Quarters in File",
            len(available_quarters)
        )

        st.divider()

        st.markdown("#### Available Quarters")

        quarter_columns = st.columns(4)

        for i, quarter_name in enumerate(["Q1", "Q2", "Q3", "Q4"]):
            with quarter_columns[i]:
                if quarter_name in available_quarters:
                    if quarter_name in selected_quarters:
                        st.success(f"● {quarter_name}")
                    else:
                        st.info(f"○ {quarter_name}")
                else:
                    st.caption(f"— {quarter_name}")

        st.divider()
        # SRO abbreviation clarification

        if sro_reference_file is not None and data is not None:

            if "Sro" in data.columns:

                all_sro_values = (
                    data["Sro"]
                    .dropna()
                    .astype(str)
                    .str.strip()
                    .unique()
                )

                unmatched_sros = sorted([
                    value for value in all_sro_values
                    if normalize_sro(value) not in sro_reference
                ])

                if unmatched_sros:

                    st.divider()

                    st.markdown("#### Unmatched SRO Abbreviations")

                    
                    st.info(
                        "Some SRO abbreviations were not found in the uploaded reference Excel. "
                        "Please clarify their full names if known. If you cannot clarify, "
                        "leave the name blank and the original abbreviation will be retained.\n\n"
                        "अपलोड की गई संदर्भ Excel फ़ाइल में कुछ SRO संक्षिप्त नाम (Abbreviations) "
                        "नहीं मिले हैं। कृपया, यदि आपको उनके पूरे नाम ज्ञात हैं, तो उन्हें दर्ज करें। "
                        "यदि आप उनका पूरा नाम नहीं बता सकते हैं, तो नाम का स्थान खाली छोड़ दें। "
                        "ऐसी स्थिति में मूल संक्षिप्त नाम ही प्रदर्शित किया जाएगा।"
                    )
                    

                    existing_clarifications = (
                        st.session_state.get(
                            "sro_user_clarifications", {}
                        )
                    )

                    clarification_data = pd.DataFrame({
                        "Abbreviation": unmatched_sros,

                        "Can you clarify?": [
                            bool(
                                existing_clarifications.get(
                                    normalize_sro(value)
                                )
                            )
                            for value in unmatched_sros
                        ],

                        "Full SRO Name": [
                            existing_clarifications.get(
                                normalize_sro(value), ""
                            )
                            for value in unmatched_sros
                        ]
                    })

                    edited_clarifications = st.data_editor(
                        clarification_data,
                        use_container_width=True,
                        hide_index=True,
                        disabled=["Abbreviation"],
                        key="sro_clarification_editor",
                        column_config={
                            "Can you clarify?": st.column_config.CheckboxColumn(
                                "Can you clarify?"
                            ),
                            "Full SRO Name": st.column_config.TextColumn(
                                "Full SRO Name"
                            )
                        }
                    )

                    # Save user clarifications
                    updated_clarifications = {}

                    for _, row in edited_clarifications.iterrows():

                        abbreviation = normalize_sro(
                            row["Abbreviation"]
                        )

                        full_name = str(
                            row["Full SRO Name"]
                        ).strip()

                        if row["Can you clarify?"] and full_name:
                            updated_clarifications[abbreviation] = full_name

                    st.session_state[
                        "sro_user_clarifications"
                    ] = updated_clarifications

                else:
                    st.success(
                        "All SRO abbreviations matched with the reference Excel."
                    )        

        st.markdown("#### Dataset Preview")

        number_of_rows = st.selectbox(
            "Rows to display",
            [10, 25, 50, 100],
            index=0
        )

        st.dataframe(
            filtered_data.head(number_of_rows),
            use_container_width=True,
            hide_index=True
        )

        with st.expander("Column Details"):

            column_info = pd.DataFrame({
                "Column Name": filtered_data.columns,
                "Data Type": filtered_data.dtypes.astype(str).values,
                "Missing Values": filtered_data.isna().sum().values
            })

            st.dataframe(
                column_info,
                use_container_width=True,
                hide_index=True
            )

    else:
        st.info("Upload a CSV file and select a quarter in the sidebar.")





# TAB 2: Field Work Completion
with tab2:
    st.subheader("Field Work Completion")

    if filtered_data is not None and not filtered_data.empty:

        # Report title
        report_title = (
            f"Report {survey_name.strip() or 'Survey'} - "
            f"Sub Round {sub_round} - "
            f"{reference_date.strftime('%B %d')}"
        )
        st.markdown(f"### {report_title}")

        # Check required columns
        required_columns = [
            "Ro",
            "Sro",
            "FsuId",
            "FirstSubmission(ENM_to_SUP)"
        ]

        missing_columns = [
            col for col in required_columns
            if col not in filtered_data.columns
        ]

        if missing_columns:
            st.error(
                "Missing required columns: "
                + ", ".join(missing_columns)
            )

        else:
            # Convert submission date to datetime
            submission_dates = pd.to_datetime(
                filtered_data["FirstSubmission(ENM_to_SUP)"].astype("string").str.strip(),
                format="%d-%m-%Y",
                errors="coerce"
            )

            # Alloted: count of FsuId for each RO/SRO.
            # This calculation does not depend on reference_date.
            table_data = (
                filtered_data
                .groupby(["Ro", "Sro"], dropna=False)
                .agg(Alloted=("FsuId", "count"))
                .reset_index()
            )

            # Completed Since Start:
            # Count unique FsuId values submitted on or before
            # the reference date. Blank or later dates are excluded.
            # Convert reference date to a timestamp
            cutoff_date = pd.Timestamp(reference_date)
            # Use ALL filtered records with a valid submission date
            # on or before the reference date
            completed_data = filtered_data.loc[
                submission_dates.notna()
                & (submission_dates<= cutoff_date)
            ].copy()

            completed_counts = (
                completed_data
                .groupby(["Ro", "Sro"], dropna=False)["FsuId"]
                .nunique()
                .reset_index(name="Completed Since Start")
            )

            # Merge completion counts with the allotment table
            table_data = table_data.merge(
                completed_counts,
                on=["Ro", "Sro"],
                how="left"
            )

            table_data["Completed Since Start"] = (
                table_data["Completed Since Start"]
                .fillna(0)
                .astype(int)
            )

            # Expected completion depends on Alloted and month number,
            # not on the reference date.
            expected_col = (
                f"Expected to be completed upto "
                f"{reference_date.strftime('%d-%m-%Y')}"
            )
            period_divisor={"Quarterly": 3, "Half-Yearly": 6,"Yearly": 12}[analysis_type]

            table_data[expected_col] = ((table_data["Alloted"] / period_divisor) * month_number).round(0).astype(int)

            # Serial number
            table_data.insert(
                0,
                "Sl. No.",
                range(1, len(table_data) + 1)
            )

            
            # Percent completion: capped at 100%
            table_data["Percent completion"] = (
                table_data["Completed Since Start"]
                .div(table_data[expected_col].replace(0, float("nan")))
                .mul(100)
                .clip(upper=100)
                .fillna(0)
                .round(2)
            )

            # Percentile completion: relative to the highest percent completion
            max_completion = table_data["Percent completion"].max()

            if max_completion > 0:
                table_data["Percentile completion"] = (
                    table_data["Percent completion"]
                    .div(max_completion)
                    .mul(100)
                    .round(2)
                )
            else:
                table_data["Percentile completion"] = 0

            # Final column order and headings
            table_data = table_data[
                [
                    "Sl. No.",
                    "Ro",
                    "Sro",
                    "Alloted",
                    expected_col,
                    "Completed Since Start",
                    "Percent completion",
                    "Percentile completion"
                ]
            ]
            # Convert SRO abbreviations into full names
            table_data = apply_sro_display_names(table_data)
            export_tab2 = table_data.copy()

            # Rename headings
            table_data = table_data.rename(
                columns={
                    "Ro": "RO",
                    "Sro": "SRO"
                }
            )

            # Display table
            
            styled_table = table_data.style.map(
                color_percentile,
                subset=["Percentile completion"]
            ).format({
                "Percent completion": "{:.2f}%",
                "Percentile completion": "{:.2f}%"
            })

            st.dataframe(
                styled_table,
                use_container_width=True,
                hide_index=True,
                height=min(35 + len(table_data) * 35, 1200)
            )


            # Percentile legend
            render_percentile_legend()

    else:
        st.info("Upload a CSV file to view Field Work Completion.")



# TAB 3: FSUs Pending with RO for more than 7 days
with tab3:
    st.subheader(f"FSUs Pending with RO for more than {submission_days} days")

    if filtered_data is not None and not filtered_data.empty:

        report_title = (
            f"Report {survey_name.strip() or 'Survey'} - "
            f"Sub Round {sub_round} - "
            f"{reference_date.strftime('%B %d')}"
        )
        st.markdown(f"### {report_title}")

        required_columns = [
            "Ro",
            "Sro",
            "FsuId",
            "FirstSubmission(ENM_to_SUP)",
            "FirstSubmission(SUP_to_DS)",
        ]

        missing_columns = [
            col for col in required_columns
            if col not in filtered_data.columns
        ]

        if missing_columns:
            st.error(
                "Missing required columns: "
                + ", ".join(missing_columns)
            )

        else:
            # Parse submission dates in DD-MM-YYYY format
            first_submission = pd.to_datetime(
                filtered_data["FirstSubmission(ENM_to_SUP)"]
                    .astype("string").str.strip(),
                format="%d-%m-%Y",
                errors="coerce"
            )

            supervisor_submission = pd.to_datetime(
                filtered_data["FirstSubmission(SUP_to_DS)"]
                    .astype("string").str.strip(),
                format="%d-%m-%Y",
                errors="coerce"
            )

            cutoff_date = pd.Timestamp(reference_date)

            # Calculate elapsed days:
            # If no first submission, elapsed days = 0.
            # If no supervisor submission, use reference date.
            # Otherwise, use supervisor submission date.
            end_date = supervisor_submission.fillna(cutoff_date)

            elapsed_days = (
                end_date - first_submission
            ).dt.days

            elapsed_days = elapsed_days.where(
                first_submission.notna(),
                0
            )

            # Subtract the allowed submission days
            allowed_days = submission_days

            filtered_data_for_delay = filtered_data.copy()
            filtered_data_for_delay["Days Delay"] = (
                elapsed_days - allowed_days
            ).clip(lower=0)

            # Count FSUs with delay greater than zero
            # and sum total delayed days by RO/SRO
            delay_summary = (
                filtered_data_for_delay
                .groupby(["Ro", "Sro"], dropna=False)
                .agg(
                    **{
                        submission_pending_col: (
                            "Days Delay",
                            lambda x: (x > 0).sum()
                        ),
                        "No of of Days Delay": (
                            "Days Delay",
                            "sum"
                        )
                    }
                )
                .reset_index()
            )

            # Completed Since Start from Tab 2 calculation
            # Recalculate with the same rule as Tab 2:
            # distinct FsuId submitted on/before reference date.
            completed_data = filtered_data.loc[
                first_submission.notna()
                & (first_submission <= cutoff_date)
            ]

            completed_counts = (
                completed_data
                .groupby(["Ro", "Sro"], dropna=False)["FsuId"]
                .nunique()
                .reset_index(name="Completed Since Start")
            )

            # Build the report table
            table_data = (
                filtered_data
                .groupby(["Ro", "Sro"], dropna=False)
                .agg(Alloted=("FsuId", "count"))
                .reset_index()
            )

            table_data = table_data.merge(
                completed_counts,
                on=["Ro", "Sro"],
                how="left"
            )

            table_data["Completed Since Start"] = (
                table_data["Completed Since Start"]
                .fillna(0)
                .astype(int)
            )

            table_data = table_data.merge(
                delay_summary,
                on=["Ro", "Sro"],
                how="left"
            )

            table_data[submission_pending_col] = (table_data[submission_pending_col].fillna(0).astype(int))

            table_data["No of of Days Delay"] = (
                table_data["No of of Days Delay"]
                .fillna(0)
                .astype(int)
            )

            # Serial number
            table_data.insert(
                0,
                "Sl. No.",
                range(1, len(table_data) + 1)
            )

            # Percentage FSU Timely submission (first time submission)
            table_data[
                "Percentage FSU Timely submission (first time submission)"
            ] = (
                100
                - (
                    table_data[submission_pending_col]
                    .div(
                        table_data["Completed Since Start"].replace(0, float("nan"))
                    )
                    * 100
                )
            ).fillna(0).clip(lower=0, upper=100).round(2)


            # Percentile Timely Submission based on percentage timely submission
            timely_col = (
                "Percentage FSU Timely submission (first time submission)"
            )

            max_timely = table_data[timely_col].max()

            if max_timely > 0:
                table_data[
                    "Percentile Timely Submission (first time submission)"
                ] = (
                    table_data[timely_col]
                    .div(max_timely)
                    .mul(100)
                    .round(2)
                )
            else:
                table_data[
                    "Percentile Timely Submission (first time submission)"
                ] = 0


            # Average Delay
            table_data["Avg Delay"] = (
                table_data["No of of Days Delay"]
                .div(table_data["Completed Since Start"].replace(0, float("nan")))
                .where(
                    table_data[
                        submission_pending_col
                    ] > 0,
                    0
                )
                .fillna(0)
                .round(2)
            )


            # Calculate average-delay percentage internally (not displayed)
            avg_delay_col = "Avg Delay"
            max_avg_delay = table_data[avg_delay_col].max()

            if max_avg_delay > 0:
                avg_delay_percentage = (
                    table_data[avg_delay_col]
                    .div(max_avg_delay)
                    .mul(100)
                )
            else:
                avg_delay_percentage = pd.Series(
                    0.0, index=table_data.index
                )

            # Calculate average-delay percentile from the percentage
            max_avg_delay_percentage = avg_delay_percentage.max()

            if max_avg_delay_percentage > 0:
                table_data[
                    "Percentile FSUs Average Delay (First Time Submission)"
                ] = (100-
                    avg_delay_percentage
                    .div(max_avg_delay_percentage)
                    .mul(100)
                ).round(2)
            else:
                table_data[
                    "Percentile FSUs Average Delay (First Time Submission)"
                ] = 100.0

            # Convert SRO abbreviations into full names
            table_data = apply_sro_display_names(table_data)

            # Rename SRO heading
            table_data = table_data.rename(
                columns={
                    "Ro": "RO",
                    "Sro": "SRO"
                }
            )
                        # Final table columns
            table_data = table_data[
                [
                    "Sl. No.",
                    "RO",
                    "SRO",
                    "Completed Since Start",
                    submission_pending_col,
                    "Percentage FSU Timely submission (first time submission)",
                    "Percentile Timely Submission (first time submission)",
                    "No of of Days Delay",
                    "Avg Delay",
                    "Percentile FSUs Average Delay (First Time Submission)"
                ]
            ]
            export_tab3 = table_data.copy()



            percentile_columns = [
                "Percentile Timely Submission (first time submission)",
                "Percentile FSUs Average Delay (First Time Submission)"
            ]

            styled_table = table_data.style.map(
                color_percentile,
                subset=percentile_columns
            ).format({
                "Percentage FSU Timely submission (first time submission)": "{:.2f}%",
                "Percentile Timely Submission (first time submission)": "{:.2f}%",
                "Avg Delay": "{:.2f}",
                "Percentile FSUs Average Delay (First Time Submission)": "{:.2f}%"
            })

            st.dataframe(
                styled_table,
                use_container_width=True,
                hide_index=True,
                height=min(35 + len(table_data) * 35, 1200)
            )
            # Percentile legend
            render_percentile_legend()
            

    else:
        st.info("Upload a CSV file to view pending FSUs.")

# TAB 4: Referred Back FSUs Pending with RO for more than 4 days
with tab4:
    st.subheader(f"Referred Back FSUs Pending with RO for more than {refer_back_days} days")

    if filtered_data is not None and not filtered_data.empty:

        report_title = (
            f"Report {survey_name.strip() or 'Survey'} - "
            f"Sub Round {sub_round} - "
            f"{reference_date.strftime('%B %d')}"
        )
        st.markdown(f"### {report_title}")

        required_columns = [
            "Ro",
            "Sro",
            "FsuId",
            "LatestReturn(DS_to_SUP)",
            "LatestSubmission(SUP_to_DS)"
        ]

        missing_columns = [
            col for col in required_columns
            if col not in filtered_data.columns
        ]

        if missing_columns:
            st.error(
                "Missing required columns: "
                + ", ".join(missing_columns)
            )

        else:
            # Parse dates in DD-MM-YYYY format
            return_dates = pd.to_datetime(
                filtered_data["LatestReturn(DS_to_SUP)"]
                    .astype("string").str.strip(),
                format="%d-%m-%Y",
                errors="coerce"
            )

            submission_dates = pd.to_datetime(
                filtered_data["LatestSubmission(SUP_to_DS)"]
                    .astype("string").str.strip(),
                format="%d-%m-%Y",
                errors="coerce"
            )

            cutoff_date = pd.Timestamp(reference_date)

            # Total refer-back FSUs received since start:
            # Count distinct FsuId with a return date on/before cutoff.
            received_data = filtered_data.loc[
                return_dates.notna()
                & (return_dates <= cutoff_date)
            ].copy()

            received_counts = (
                received_data
                .groupby(["Ro", "Sro"], dropna=False)["FsuId"]
                .nunique()
                .reset_index(
                    name="Total number of refer-back FSUs received Since start"
                )
            )

            # Calculate elapsed days from the latest refer-back date.
            # Calculate elapsed days using the specified date rules
            elapsed_days = pd.Series(
                0,
                index=filtered_data.index,
                dtype="int64"
            )

            valid_return = (
                return_dates.notna()
                & (return_dates <= cutoff_date)
            )

            # Case 1: LatestReturn is blank -> elapsed days = 0
            # Case 2: LatestSubmission is after reference date
            submission_after_cutoff = (
                valid_return
                & submission_dates.notna()
                & (submission_dates > cutoff_date)
            )

            elapsed_days.loc[submission_after_cutoff] = (
                submission_dates.loc[submission_after_cutoff]
                - cutoff_date
            ).dt.days

            # Case 3: LatestSubmission is before LatestReturn
            submission_before_return = (
                valid_return
                & submission_dates.notna()
                & (submission_dates < return_dates)
                & ~submission_after_cutoff
            )

            elapsed_days.loc[submission_before_return] = (
                cutoff_date - return_dates.loc[submission_before_return]
            ).dt.days

            # Case 4: Otherwise, elapsed days = submission date - return date
            normal_submission = (
                valid_return
                & submission_dates.notna()
                & ~submission_after_cutoff
                & ~submission_before_return
            )

            elapsed_days.loc[normal_submission] = (
                submission_dates.loc[normal_submission]
                - return_dates.loc[normal_submission]
            ).dt.days

            # If LatestSubmission is blank, use reference date - LatestReturn
            submission_blank = (
                valid_return
                & submission_dates.isna()
            )

            elapsed_days.loc[submission_blank] = (
                cutoff_date - return_dates.loc[submission_blank]
            ).dt.days

            elapsed_days = elapsed_days.clip(lower=0)

            # Subtract the four allowed days.
            # Only positive delay is counted.
            delay_data = filtered_data[
                ["Ro", "Sro", "FsuId"]
            ].copy()

            delay_data["Days Delay"] = (
                elapsed_days - refer_back_days
            ).clip(lower=0)

            # One delay value per FSU within each RO/SRO
            fsu_delay = (
                delay_data
                .groupby(
                    ["Ro", "Sro", "FsuId"],
                    dropna=False
                )["Days Delay"]
                .max()
                .reset_index()
            )

            # Summarise delayed FSUs and total delay days by RO/SRO
            delay_summary = (
                fsu_delay
                .groupby(["Ro", "Sro"], dropna=False)
                .agg(
                    **{
                        refer_back_pending_col: (
                            "Days Delay",
                            lambda x: (x > 0).sum()
                        ),
                        "No of of Days Delay": (
                            "Days Delay",
                            "sum"
                        )
                    }
                )
                .reset_index()
            )

            # Create one row for every RO/SRO combination
            table_data = (
                filtered_data
                .groupby(["Ro", "Sro"], dropna=False)
                .size()
                .reset_index(name="_rows")
                .drop(columns="_rows")
            )

            # Merge received refer-back counts
            table_data = table_data.merge(
                received_counts,
                on=["Ro", "Sro"],
                how="left"
            )

            # Merge delay summary
            table_data = table_data.merge(
                delay_summary,
                on=["Ro", "Sro"],
                how="left"
            )

            received_col = (
                "Total number of refer-back FSUs received Since start"
            )

            pending_col = refer_back_pending_col

            table_data[received_col] = (
                table_data[received_col]
                .fillna(0)
                .astype(int)
            )

            table_data[pending_col] = (
                table_data[pending_col]
                .fillna(0)
                .astype(int)
            )

            table_data["No of of Days Delay"] = (
                table_data["No of of Days Delay"]
                .fillna(0)
                .astype(int)
            )

            # Percentage FSU Timely submission (Referred Back)
            timely_col = (
                "Percentage FSU Timely submission (Referred Back)"
            )

            table_data[timely_col] = (
                100
                - (
                    table_data[pending_col]
                    .div(table_data[received_col].replace(0, float("nan")))
                    * 100
                )
            ).fillna(100).clip(0, 100).round(2)

            # Percentile Timely Submission (RB)
            percentile_rb_col = (
                "Percentile Timely Submission Refer Back"
            )

            max_timely = table_data[timely_col].max()

            if max_timely > 0:
                table_data[percentile_rb_col] = (
                    table_data[timely_col]
                    .div(max_timely)
                    .mul(100)
                    .round(2)
                )
            else:
                table_data[percentile_rb_col] = 100

            # Average delay:
            # If delayed FSUs exist, total delay / received FSUs.
            table_data["average Delay"] = (
                table_data["No of of Days Delay"]
                .div(
                    table_data[received_col].replace(
                        0, float("nan")
                    )
                )
                .where(table_data[pending_col] > 0, 0)
                .fillna(0)
                .round(2)
            )

            # Calculate average-delay percentage internally (not displayed)
            final_percentile_col = (
                "Percentile Timely Submission (Referred Back Average Delay)"
            )

            max_avg_delay = table_data["average Delay"].max()

            if max_avg_delay > 0:
                avg_delay_percentage = (100-
                    table_data["average Delay"]
                    .div(max_avg_delay)
                    .mul(100)
                )
            else:
                avg_delay_percentage = pd.Series(
                    100.0, index=table_data.index
                )

            # Calculate average-delay percentile from the percentage
            max_avg_delay_percentage = avg_delay_percentage.max()

            if max_avg_delay_percentage > 0:
                table_data[final_percentile_col] = (
                    avg_delay_percentage
                    .div(max_avg_delay_percentage)
                    .mul(100)
                ).round(2)
            else:
                table_data[final_percentile_col] = 0.0

            # Serial number
            table_data.insert(
                0,
                "Sl. No.",
                range(1, len(table_data) + 1)
            )

            # Convert SRO abbreviations into full names
            table_data = apply_sro_display_names(table_data)

            # Rename RO/SRO headings
            table_data = table_data.rename(
                columns={
                    "Ro": "RO",
                    "Sro": "SRO"
                }
            )
            # Final table column order
            table_data = table_data[
                [
                    "Sl. No.",
                    "RO",
                    "SRO",
                    received_col,
                    pending_col,
                    timely_col,
                    percentile_rb_col,
                    "No of of Days Delay",
                    "average Delay",
                    final_percentile_col
                ]
            ]
            export_tab4 = table_data.copy()


            styled_table = table_data.style.map(
                color_percentile,
                subset=[
                    percentile_rb_col,
                    final_percentile_col
                ]
            ).format({
                timely_col: "{:.2f}%",
                percentile_rb_col: "{:.2f}%",
                "average Delay": "{:.2f}",
                final_percentile_col: "{:.2f}%"
            })

            st.dataframe(
                styled_table,
                use_container_width=True,
                hide_index=True,
                height=min(35 + len(table_data) * 35, 1200)
            )

            # Percentile legend
            render_percentile_legend()

    else:
        st.info("Upload a CSV file to view referred-back FSUs.")


# TAB 5: Uniformity in Month-wise Field Work Submission to DS
with tab5:
    st.subheader("Uniformity in Month-wise Field Work Submission to DS")

    if filtered_data is not None and not filtered_data.empty:

        required_columns = [
            "Ro", "Sro", "FsuId", "FirstSubmission(SUP_to_DS)"
        ]

        missing_columns = [
            col for col in required_columns
            if col not in filtered_data.columns
        ]

        if missing_columns:
            st.error(
                "Missing required columns: "
                + ", ".join(missing_columns)
            )

        else:
            # Parse submission dates
            submission_dates = pd.to_datetime(
                filtered_data["FirstSubmission(SUP_to_DS)"]
                .astype("string")
                .str.strip(),
                format="%d-%m-%Y",
                errors="coerce"
            )

            # Find months available in the data
            # Find months available in the data, up to the reference date
            available_dates = submission_dates.dropna()
            cutoff_date = pd.Timestamp(reference_date)

            available_dates = available_dates[available_dates <= cutoff_date]

            if available_dates.empty:
                st.warning(
                    "No submission dates are available on or before "
                    "the selected reference date."
                )

            else:
                available_months = sorted(
                    available_dates.dt.to_period("M").unique(),
                    reverse=True
                )

                # Number of months depends on analysis type
                max_uniformity_months = {
                    "Quarterly": 3,
                    "Half-Yearly": 6,
                    "Yearly": 12
                }[analysis_type]

                uniformity_months = st.selectbox(
                    "Number of months to display",
                    options=list(range(1, max_uniformity_months + 1)),
                    index=max_uniformity_months - 1,
                    key="uniformity_months"
                )

                # Only allow ending months with enough preceding months
                valid_ending_months = [
                    month for month in available_months
                    if all(
                        (month - offset).start_time <= cutoff_date
                        for offset in range(uniformity_months)
                    )
                ]

                if not valid_ending_months:
                    st.warning(
                        f"No valid ending month is available for "
                        f"{uniformity_months} month(s) ending on or before "
                        f"{cutoff_date.strftime('%B %Y')}."
                    )

                else:
                    month_options = {
                        str(month): month.strftime("%B %Y")
                        for month in valid_ending_months
                    }

                    selected_month_key = st.selectbox(
                        "Select ending month",
                        options=list(month_options.keys()),
                        format_func=lambda month: month_options[month],
                        key="uniformity_ending_month"
                    )

                    selected_month = pd.Period(
                        selected_month_key, freq="M"
                    )

                    # Generate the selected month and preceding months
                    selected_months = [
                        selected_month - offset
                        for offset in reversed(range(uniformity_months))
                    ]

                    st.caption(
                        "Months displayed: "
                        + ", ".join(
                            month.strftime("%B %Y")
                            for month in selected_months
                        )
                    )
                report_title = (
                    f"Report {survey_name.strip() or 'Survey'} "
                    f"{reference_date.year} - Sub Round {sub_round} - "
                    f"{reference_date.strftime('%B %d')}"
                )
                st.markdown(f"### {report_title}")

                cutoff_date = pd.Timestamp(reference_date)

                # Start with one row per RO/SRO combination
                table_data = (
                    filtered_data
                    .groupby(["Ro", "Sro"], dropna=False)
                    .agg(Alloted=("FsuId", "count"))
                    .reset_index()
                )

                month_columns = []

                # Create three submission bands for every selected month
                for month_period in selected_months:
                    month_start = month_period.start_time
                    month_end = month_period.end_time.normalize()

                    # Respect the report reference date
                    effective_end = min(month_end, cutoff_date)

                    month_label = month_period.strftime("%b %Y")

                    month_mask = (
                        submission_dates.notna()
                        & (submission_dates >= month_start)
                        & (submission_dates <= effective_end)
                    )

                    month_data = filtered_data.loc[month_mask].copy()
                    month_data["_submission_date"] = (
                        submission_dates.loc[month_mask]
                    )
                    month_data["_day"] = (
                        month_data["_submission_date"].dt.day
                    )

                    for band_name, lower_day, upper_day in [
                        ("1-10", 1, 10),
                        ("11-20", 11, 20),
                        ("21-end", 21, 31)
                    ]:
                        count_col = f"{month_label}: {band_name}"
                        month_columns.append(count_col)

                        band_data = month_data.loc[
                            month_data["_day"].between(
                                lower_day, upper_day
                            )
                        ]

                        band_counts = (
                            band_data
                            .groupby(
                                ["Ro", "Sro"], dropna=False
                            )["FsuId"]
                            .nunique()
                            .reset_index(name=count_col)
                        )

                        table_data = table_data.merge(
                            band_counts,
                            on=["Ro", "Sro"],
                            how="left"
                        )

                        table_data[count_col] = (
                            table_data[count_col]
                            .fillna(0)
                            .astype(int)
                        )

                # Calculate Mean Deviation from Uniform Submission
                target_denominator = {
                    "Quarterly": 9,
                    "Half-Yearly": 18,
                    "Yearly": 36
                }[analysis_type]

                number_of_periods = len(month_columns)

                def calculate_mean_deviation(row):
                    allotted = row["Alloted"]

                    if allotted == 0 or number_of_periods == 0:
                        return 0.0

                    deviations = [
                        abs((row[col] / allotted * 100) - (100 / target_denominator))
                        for col in month_columns
                    ]

                    return round(
                         (sum(deviations) / number_of_periods),
                        2
                    )

                table_data["Mean Deviation from Uniform Submission"] = (
                    table_data.apply(calculate_mean_deviation, axis=1)
                )

                # Calculate Percentage from Mean Deviation
                max_mean_deviation = table_data[
                    "Mean Deviation from Uniform Submission"
                ].max()

                if max_mean_deviation > 0:
                    table_data["Percentage"] = (100-
                        table_data["Mean Deviation from Uniform Submission"]
                        / max_mean_deviation
                        * 100
                    ).round(2)
                else:
                    table_data["Percentage"] = 0.0

                # Calculate Percentile from Percentage
                max_percentage = table_data["Percentage"].max()

                if max_percentage > 0:
                    table_data["Percentile"] = (
                        table_data["Percentage"] / max_percentage * 100
                    ).round(2)
                else:
                    table_data["Percentile"] = 0.0


                # Serial numbers and display headings
                table_data.insert(
                    0, "Sl. No.", range(1, len(table_data) + 1)
                )

                # Convert SRO abbreviations into full names
                table_data = apply_sro_display_names(table_data)

                # Rename headings
                table_data = table_data.rename(
                    columns={"Ro": "RO", "Sro": "SRO"}
                )

                final_columns = [
                    "Sl. No.", "RO", "SRO", "Alloted"
                ] + month_columns + [
                    "Mean Deviation from Uniform Submission",
                    "Percentage",
                    "Percentile"
                ]

                table_data = table_data[final_columns]
                export_tab5 = table_data.copy()

                # Apply percentile color coding
                styled_table = table_data.style.map(
                    color_percentile,
                    subset=["Percentile"]
                )

                styled_table = table_data.style.map(
                    color_percentile,
                    subset=["Percentile"]
                ).format({
                    "Mean Deviation from Uniform Submission": "{:.2f}",
                    "Percentage": "{:.2f}",
                    "Percentile": "{:.2f}"
                })

                st.dataframe(
                    styled_table,
                    use_container_width=True,
                    hide_index=True,
                    height=min(35 + len(table_data) * 35, 1200)
                )

                # Percentile legend
                render_percentile_legend()

    else:
        st.info(
            "Upload a CSV file to view Uniformity in Month-wise "
            "Field Work Submission to DS."
        )



# =====================================================
# TAB 6: ZO SCRUTINY
# =====================================================

with tab6:
    st.subheader("ZO Level Scrutiny")

    report_title = (
        f"Report {survey_name.strip() or 'Survey'} - "
        f"Sub Round {sub_round} - "
        f"{reference_date.strftime('%B %d')}"
    )

    st.markdown(f"### {report_title}")

    if zo_scrutiny_data is not None and not zo_scrutiny_data.empty:

        display_zo_data = zo_scrutiny_data.copy()

        zo_percentile_columns = [
            "ZO scrutiny percentile"
        ]

        styled_zo_table = display_zo_data.style.map(
            color_percentile,
            subset=zo_percentile_columns
        ).format({
            "Total grading alloted at ZO during scrutiny": "{:.0f}",
            "ZO scrutiny percentile": "{:.2f}"
        })

        st.dataframe(
            styled_zo_table,
            use_container_width=True,
            hide_index=True,
            height=min(35 + len(display_zo_data) * 35, 1200)
        )

        render_percentile_legend()

    else:
        st.info(
            "Upload the ZO Scrutiny Excel file from the sidebar "
            "to view this table."
        )


# =====================================================
# INITIALISE EXCEL EXPORT SHEETS
# =====================================================

export_sheets = {}

# Add existing dashboard tables if they have been generated
if "export_tab2" in globals():
    export_sheets["Field Work Completion"] = export_tab2.copy()

if "export_tab3" in globals():
    export_sheets["FSUs Pending with RO"] = export_tab3.copy()

if "export_tab4" in globals():
    export_sheets["Referred Back FSUs"] = export_tab4.copy()

if "export_tab5" in globals():
    export_sheets["Uniformity in Submission"] = export_tab5.copy()


# =====================================================
# ADD ZO SCRUTINY TO EXCEL EXPORT
# =====================================================

if zo_scrutiny_data is not None and not zo_scrutiny_data.empty:
    export_sheets["ZO Scrutiny"] = zo_scrutiny_data.copy()
# =====================================================
# CREATE CONSOLIDATED SHEET
# =====================================================

consolidated_group_headers = []

required_export_tabs = [
    "export_tab2",
    "export_tab3",
    "export_tab4",
    "export_tab5"
]

if (
    all(name in globals() for name in required_export_tabs)
    and zo_scrutiny_data is not None
    and not zo_scrutiny_data.empty
):

    def get_consolidated_data(source, percentile_columns):

        data = source.copy()

        data = data.rename(
            columns={
                "Ro": "RO",
                "Sro": "SRO"
            }
        )

        required = ["RO", "SRO"] + percentile_columns

        missing = [
            col for col in required
            if col not in data.columns
        ]

        if missing:
            raise KeyError(
                "Missing columns for Consolidated Sheet: "
                + ", ".join(missing)
            )

        data = data[required].copy()

        # Standardise matching keys
        for col in ["RO", "SRO"]:
            data[col] = data[col].astype("string").str.strip()

        return data

    # -------------------------------------------------
    # TAB 2: FIELD WORK COMPLETION
    # -------------------------------------------------

    consolidated = get_consolidated_data(
        export_tab2,
        ["Percentile completion"]
    )

    consolidated = consolidated.rename(
        columns={
            "Percentile completion": "Percentile Completion"
        }
    )

    # -------------------------------------------------
    # TAB 3: FIRST-TIME SUBMISSION
    # -------------------------------------------------

    tab3_data = get_consolidated_data(
        export_tab3,
        [
            "Percentile Timely Submission (first time submission)",
            "Percentile FSUs Average Delay (First Time Submission)"
        ]
    )

    tab3_data = tab3_data.rename(
        columns={
            "Percentile Timely Submission (first time submission)":
                "Percentile FSUs Timely Submission (First Time Submission)",

            "Percentile FSUs Average Delay (First Time Submission)":
                "Percentile FSUs Average Delay (First Time Submission)"
        }
    )

    consolidated = consolidated.merge(
        tab3_data,
        on=["RO", "SRO"],
        how="left",
        validate="one_to_one"
    )

    # -------------------------------------------------
    # TAB 4: REFERRED-BACK SUBMISSION
    # -------------------------------------------------

    tab4_data = get_consolidated_data(
        export_tab4,
        [
            percentile_rb_col,
            final_percentile_col
        ]
    )

    tab4_data = tab4_data.rename(
        columns={
            percentile_rb_col:
                "Percentile FSUs Timely Submission (Refer Back)",

            final_percentile_col:
                "Percentile FSUs Average Delay (Refer Back)"
        }
    )

    consolidated = consolidated.merge(
        tab4_data,
        on=["RO", "SRO"],
        how="left",
        validate="one_to_one"
    )

    # -------------------------------------------------
    # TAB 5: UNIFORM SUBMISSION
    # -------------------------------------------------

    tab5_data = get_consolidated_data(
        export_tab5,
        ["Percentile"]
    )

    tab5_data = tab5_data.rename(
        columns={
            "Percentile": "Percentile Uniform Submission"
        }
    )

    consolidated = consolidated.merge(
        tab5_data,
        on=["RO", "SRO"],
        how="left",
        validate="one_to_one"
    )

    # -------------------------------------------------
    # ZO SCRUTINY
    # -------------------------------------------------

    zo_data = get_consolidated_data(
        zo_scrutiny_data,
        ["ZO scrutiny percentile"]
    )

    consolidated = consolidated.merge(
        zo_data,
        on=["RO", "SRO"],
        how="left",
        validate="one_to_one"
    )

    # -------------------------------------------------
    # SEVEN PERCENTILE COMPONENTS
    # -------------------------------------------------

    consolidated_percentile_columns = [
        "Percentile Completion",
        "Percentile FSUs Timely Submission (First Time Submission)",
        "Percentile FSUs Average Delay (First Time Submission)",
        "Percentile FSUs Timely Submission (Refer Back)",
        "Percentile FSUs Average Delay (Refer Back)",
        "Percentile Uniform Submission",
        "ZO scrutiny percentile"
    ]

    # Convert percentile columns to numeric.
    # An RO/SRO without a matching ZO record gets 0.
    for col in consolidated_percentile_columns:

        consolidated[col] = pd.to_numeric(
            consolidated[col],
            errors="coerce"
        ).fillna(0)

    # -------------------------------------------------
    # TOTAL PERCENTILE
    # -------------------------------------------------

    consolidated["Total Percentile"] = (
        consolidated[consolidated_percentile_columns]
        .sum(axis=1)
        .round(2)
    )

    # -------------------------------------------------
    # DYNAMIC SURVEY PERCENTILE
    # -------------------------------------------------

    survey_percentile_heading = (
        f"{survey_name.strip() or 'Survey'} Percentile"
    )

    maximum_total = consolidated["Total Percentile"].max()

    if maximum_total > 0:
        consolidated[survey_percentile_heading] = (
            consolidated["Total Percentile"]
            .div(maximum_total)
            .mul(100)
            .round(2)
        )
    else:
        consolidated[survey_percentile_heading] = 0.0


    # -------------------------------------------------
    # SERIAL NUMBER GROUPED BY RO
    # -------------------------------------------------

    # SERIAL NUMBER - EVERY ROW
    consolidated.insert(
        0,
        "Sl. No.",
        range(1, len(consolidated) + 1)
    )
    
    # -------------------------------------------------
    # FINAL COLUMN ORDER
    # -------------------------------------------------

    consolidated = consolidated[
        [
            "Sl. No.",
            "RO",
            "SRO",
            *consolidated_percentile_columns,
            "Total Percentile",
            survey_percentile_heading
        ]
    ]

    export_sheets["Consolidated Sheet"] = consolidated

    # -------------------------------------------------
    # GROUP HEADINGS
    # -------------------------------------------------

    consolidated_group_headers = [
        (1, 3, "RO/SRO Name"),
        (4, 4, "Month-wise Field Work Completion"),
        (5, 6, f"FSUs Pending with RO for more than {submission_days} days"),
        (7, 8, f"Referred Back FSUs Pending with RO for more than {refer_back_days} days"),
        (9, 9, "Uniform Submission"),
        (10, 10, "ZO level Scrutiny"),
        (11, 12, "Performance")
    ]


# =====================================================
# EXPORT EXCEL WORKBOOK
# =====================================================

if export_sheets:

    excel_buffer = io.BytesIO()

    report_heading = (
        f"Report {survey_name.strip() or 'Survey'} - "
        f"Sub Round {sub_round} - "
        f"{reference_date.strftime('%B %d, %Y')}"
    )

    with pd.ExcelWriter(
        excel_buffer,
        engine="openpyxl"
    ) as writer:

        for sheet_name, sheet_data in export_sheets.items():

            # Write data starting from row 3
            sheet_data.to_excel(
                writer,
                sheet_name=sheet_name,
                index=False,
                startrow=2
            )

            ws = writer.sheets[sheet_name]

            max_col = len(sheet_data.columns)
            last_col = get_column_letter(max_col)

            # -------------------------------------------------
            # REPORT HEADING
            # -------------------------------------------------

            ws.merge_cells(
                start_row=1,
                start_column=1,
                end_row=1,
                end_column=max_col
            )

            heading_cell = ws.cell(row=1, column=1)
            heading_cell.value = report_heading

            heading_cell.font = Font(
                name="Arial",
                size=14,
                bold=True,
                color="FFFFFF"
            )

            heading_cell.fill = PatternFill(
                "solid",
                fgColor="17365D"
            )

            heading_cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

            ws.row_dimensions[1].height = 32

            # -------------------------------------------------
            # GROUP HEADINGS FOR CONSOLIDATED SHEET
            # -------------------------------------------------
            if sheet_name in ["Consolidated Sheet", "ZO Scrutiny"]:

                if sheet_name == "Consolidated Sheet":
                    group_headers_to_write = consolidated_group_headers

                else:
                    group_headers_to_write = [
                        (1, 3, "RO/SRO Name"),
                        (4, 5, "ZO level Scrutiny")
                    ]

                for start_col, end_col, group_label in group_headers_to_write:

                    if start_col != end_col:
                        ws.merge_cells(
                            start_row=2,
                            start_column=start_col,
                            end_row=2,
                            end_column=end_col
                        )

                    group_cell = ws.cell(
                        row=2,
                        column=start_col
                    )

                    group_cell.value = group_label

                    group_cell.font = Font(
                        bold=True,
                        color="FFFFFF",
                        size=10
                    )

                    group_cell.fill = PatternFill(
                        "solid",
                        fgColor="17365D"
                    )

                    group_cell.alignment = Alignment(
                        horizontal="center",
                        vertical="center",
                        wrap_text=True
                    )

                for cell in ws[2]:
                    cell.fill = PatternFill(
                        "solid",
                        fgColor="17365D"
                    )

                    cell.alignment = Alignment(
                        horizontal="center",
                        vertical="center",
                        wrap_text=True
                    )

                ws.row_dimensions[2].height = 40
    # -------------------------------------------------
            # COLUMN HEADINGS
            # -------------------------------------------------

            for cell in ws[3]:

                cell.font = Font(
                    bold=True,
                    color="FFFFFF",
                    size=10
                )

                cell.fill = PatternFill(
                    "solid",
                    fgColor="176B87"
                )

                cell.alignment = Alignment(
                    horizontal="center",
                    vertical="center",
                    wrap_text=True
                )

                cell.border = Border(
                    bottom=Side(
                        style="thin",
                        color="FFFFFF"
                    )
                )

            ws.row_dimensions[3].height = 45

            # -------------------------------------------------
            # TABLE FORMATTING
            # -------------------------------------------------

            thin_border = Border(
                left=Side(style="thin", color="D9E2F3"),
                right=Side(style="thin", color="D9E2F3"),
                top=Side(style="thin", color="D9E2F3"),
                bottom=Side(style="thin", color="D9E2F3")
            )

            for row in ws.iter_rows(
                min_row=4,
                max_row=3 + len(sheet_data),
                max_col=max_col
            ):

                for cell in row:

                    cell.border = thin_border

                    cell.alignment = Alignment(
                        vertical="center",
                        horizontal="center"
                    )

            # -------------------------------------------------
            # PERCENTILE COLOUR CODING
            # -------------------------------------------------

            percentile_columns = [
                index + 1
                for index, column in enumerate(sheet_data.columns)
                if "percentile" in str(column).lower()
            ]

            for col_num in percentile_columns:

                for row_num in range(
                    4,
                    4 + len(sheet_data)
                ):

                    cell = ws.cell(
                        row=row_num,
                        column=col_num
                    )

                    try:

                        value = float(cell.value)

                        if value <= 50.49:
                            fill_color = "8B0000"
                            font_color = "FFFFFF"

                        elif value <= 80.49:
                            fill_color = "E65A2E"
                            font_color = "FFFFFF"

                        elif value <= 90.49:
                            fill_color = "FFB000"
                            font_color = "000000"

                        else:
                            fill_color = "006400"
                            font_color = "FFFFFF"

                        cell.fill = PatternFill(
                            "solid",
                            fgColor=fill_color
                        )

                        cell.font = Font(
                            color=font_color,
                            bold=True
                        )

                    except (ValueError, TypeError):
                        pass

            # -------------------------------------------------
            # PERCENTILE LEGEND
            # -------------------------------------------------

            legend_start = 5 + len(sheet_data)

            ws.cell(
                row=legend_start,
                column=1
            ).value = "PERCENTILE LEGEND"

            ws.cell(
                row=legend_start,
                column=1
            ).font = Font(
                bold=True,
                size=11,
                color="17365D"
            )

            legend_items = [
                ("91–100", "Outstanding", "006400", "FFFFFF"),
                ("81–90", "Good", "FFB000", "000000"),
                ("51–80", "Average", "E65A2E", "FFFFFF"),
                ("0–50", "Require attention", "8B0000", "FFFFFF")
            ]

            for index, item in enumerate(legend_items):

                score, meaning, fill_color, font_color = item

                legend_row = legend_start + index + 1

                swatch = ws.cell(
                    row=legend_row,
                    column=1
                )

                swatch.fill = PatternFill(
                    "solid",
                    fgColor=fill_color
                )

                swatch.border = thin_border

                score_cell = ws.cell(
                    row=legend_row,
                    column=2
                )

                score_cell.value = score
                score_cell.font = Font(bold=True)

                score_cell.alignment = Alignment(
                    horizontal="center"
                )

                meaning_cell = ws.cell(
                    row=legend_row,
                    column=3
                )

                meaning_cell.value = meaning
                meaning_cell.font = Font(
                    color="000000"
                )

            # -------------------------------------------------
            # EXCEL FOOTER
            # -------------------------------------------------

            footer_row = legend_start + 7

            ws.merge_cells(
                start_row=footer_row,
                start_column=1,
                end_row=footer_row,
                end_column=max_col
            )

            footer_cell = ws.cell(
                row=footer_row,
                column=1
            )

            footer_cell.value = (
                "© 2026 Ministry of Statistics and "
                f"Programme Implementation | "
                f"{survey_name.strip() or 'Survey'} | "
                "Coordination and Quality Control Division (C&QCD)"
            )

            footer_cell.font = Font(
                name="Arial",
                size=10,
                bold=True,
                color="FFFFFF"
            )

            footer_cell.fill = PatternFill(
                "solid",
                fgColor="17365D"
            )

            footer_cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True
            )

            ws.row_dimensions[footer_row].height = 25

            # Developer credit
            ws.merge_cells(
                start_row=footer_row + 1,
                start_column=1,
                end_row=footer_row + 1,
                end_column=max_col
            )

            developer_cell = ws.cell(
                row=footer_row + 1,
                column=1
            )

            developer_cell.value = (
                "Developed by: Nency Agrawal| Intern| "
                "North Zone FOD| Jaipur"
            )

            developer_cell.font = Font(
                name="Arial",
                size=9,
                italic=True,
                color="FFFFFF"
            )

            developer_cell.fill = PatternFill(
                "solid",
                fgColor="17365D"
            )

            developer_cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

            ws.row_dimensions[footer_row + 1].height = 22

            # Repeating footer when printed
            ws.oddFooter.center.text = (
                "&B© 2026 Ministry of Statistics and "
                "Programme Implementation"
            )

            ws.oddFooter.right.text = (
                "Developed by Nency Agrawal"
            )

            # -------------------------------------------------
            # COLUMN WIDTHS
            # -------------------------------------------------

            for col_num in range(1, max_col + 1):

                column_letter = get_column_letter(col_num)

                if sheet_name == "Consolidated Sheet":

                    column_name = sheet_data.columns[col_num - 1]

                    if column_name == "Sl. No.":
                        width = 9

                    elif column_name in ["RO", "SRO"]:
                        width = 20

                    else:
                        width = 22

                    ws.column_dimensions[column_letter].width = width

                else:

                    max_length = max(
                        len(
                            str(
                                ws.cell(
                                    row=row_num,
                                    column=col_num
                                ).value or ""
                            )
                        )
                        for row_num in range(
                            3,
                            4 + len(sheet_data)
                        )
                    )

                    ws.column_dimensions[column_letter].width = min(
                        max(max_length + 4, 14),
                        35
                    )

            # Make legend columns readable
            ws.column_dimensions["A"].width = max(
                ws.column_dimensions["A"].width,
                18
            )

            ws.column_dimensions["B"].width = max(
                ws.column_dimensions["B"].width,
                16
            )

            ws.column_dimensions["C"].width = max(
                ws.column_dimensions["C"].width,
                22
            )

            # -------------------------------------------------
            # FREEZE PANES AND FILTERS
            # -------------------------------------------------

            ws.freeze_panes = (
                "D4"
                if sheet_name in ["Consolidated Sheet", "ZO Scrutiny"]
                else "A4"
            )

            ws.auto_filter.ref = (
                f"A3:{last_col}{3 + len(sheet_data)}"
            )

    excel_buffer.seek(0)

    download_placeholder.download_button(
        label="📥 Download Consolidated Excel",
        data=excel_buffer.getvalue(),
        file_name=(
            f"{survey_name.strip() or 'Survey'}_"
            f"{date.today().strftime('%d-%m-%Y')}.xlsx"
        ),
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        key="consolidated_excel_download"
    )

else:

    download_placeholder.info(
        "Upload a CSV file to generate the consolidated Excel report."
    )
# =====================================================
# STICKY DASHBOARD FOOTER
# =====================================================

footer_html = f"""
<div class="dashboard-footer">
    <div>
        © 2026 Ministry of Statistics and Programme Implementation
        | {html.escape(survey_name.strip() or "Survey")}
        | Coordination and Quality Control Division (C&QCD)
    </div>
    <div class="footer-developer">
        Developed by: Nency Agrawal | Intern| North Zone FOD| Jaipur
    </div>
</div>
"""

st.markdown("""
<style>
.dashboard-footer {
    position: fixed;
    bottom: 0;
    left: 0;
    width: 100%;
    background-color: #17365D;
    color: white;
    padding: 10px 20px;
    text-align: center;
    font-size: 12px;
    z-index: 999999;
    box-shadow: 0 -2px 8px rgba(0,0,0,0.12);
}

.footer-developer {
    font-size: 11px;
    margin-top: 3px;
    opacity: 0.85;
}

/* Keep dashboard content clear of the footer */
.stMainBlockContainer {
    padding-bottom: 75px;
}
</style>
""", unsafe_allow_html=True)

st.markdown(footer_html, unsafe_allow_html=True)


