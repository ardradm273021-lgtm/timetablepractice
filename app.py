import streamlit as st
import pandas as pd
import io
import datetime

# Page configuration for a premium, clean look
st.set_page_config(
    page_title="Operational Resource Scheduler",
    page_icon="📅",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Premium UI CSS styling injection
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap');
    
    html, body, [class*="css"] {
        font-family: 'Inter', sans-serif;
    }
    
    /* Main container background */
    .stApp {
        background-color: #f8fafc;
    }
    
    /* Header section styling */
    .main-header {
        background: linear-gradient(135deg, #1e293b 0%, #0f172a 100%);
        color: white;
        padding: 2rem;
        border-radius: 12px;
        margin-bottom: 2rem;
        box-shadow: 0 4px 6px -1px rgb(0 0 0 / 0.1), 0 2px 4px -2px rgb(0 0 0 / 0.1);
    }
    
    .main-header h1 {
        color: white !important;
        font-weight: 700;
        margin-bottom: 0.5rem;
    }
    
    .main-header p {
        color: #94a3b8;
        font-size: 1.1rem;
        margin: 0;
    }
    
    /* Card styling */
    .premium-card {
        background-color: white;
        padding: 1.5rem;
        border-radius: 8px;
        border: 1px solid #e2e8f0;
        box-shadow: 0 1px 3px 0 rgb(0 0 0 / 0.1), 0 1px 2px -1px rgb(0 0 0 / 0.1);
        margin-bottom: 1.5rem;
    }
    
    /* Info icons and labels */
    .field-label {
        font-weight: 600;
        color: #334155;
        display: flex;
        align-items: center;
        gap: 6px;
    }
    
    .info-icon {
        cursor: pointer;
        color: #64748b;
        font-size: 0.85rem;
        border: 1px solid #cbd5e1;
        border-radius: 50%;
        width: 16px;
        height: 16px;
        display: inline-flex;
        align-items: center;
        justify-content: center;
        font-weight: bold;
    }
</style>
""", unsafe_allow_payout=True)

# ----------------- Helper: How to Use Guide -----------------
def show_how_to_use():
    with st.sidebar:
        st.markdown("### 📖 How to Use")
        st.info(
            "Welcome to the Timetable Scheduler! Follow these simple steps to generate your shift schedules:\n\n"
            "1. **Download the Template**: Click the 'Download Excel Template' button to get a pre-formatted template.\n"
            "2. **Fill in Data**: Add your resources (e.g., staff, doctors) and departments mapping mapping limits.\n"
            "3. **Upload Filled Template**: Drag and drop the Excel file into the uploader.\n"
            "4. **Review Parsed Data**: If validation succeeds, you will see a summary. If it fails, a clear report of rows and columns with incorrect data will guide you on what to fix."
        )

# ----------------- Helper: Generate Excel Template -----------------
def generate_template():
    # Sheet 1: Resources
    res_cols = [
        "Resource_ID", "Resource_Name", "Min_Days", "Max_Days", 
        "Min_Hours", "Max_Hours", "Default_Absent_Days", "Custom_Absent_Dates"
    ]
    res_data = [
        ["R1", "Dr. Smith", 15, 22, 80, 160, "Saturday, Sunday", "2026-07-20, 2026-07-21"],
        ["R2", "Dr. Jones", 10, 20, 60, 120, "Saturday, Sunday", "2026-07-15"]
    ]
    df_res = pd.DataFrame(res_data, columns=res_cols)

    # Sheet 2: Departments
    dept_cols = [
        "Dept_ID", "Dept_Name", "Resource_Mapping_IDs", "Min_Dept_Hours", "Max_Dept_Hours"
    ]
    dept_data = [
        ["D1", "Cardiology", "R1, R2", 100, 200],
        ["D2", "Emergency", "R2", 80, 150]
    ]
    df_dept = pd.DataFrame(dept_data, columns=dept_cols)

    # Write to memory buffer
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df_res.to_excel(writer, sheet_name='Resources', index=False)
        df_dept.to_excel(writer, sheet_name='Departments', index=False)
    
    return output.getvalue()

# ----------------- Parser & Validation Engine -----------------
def validate_excel(file):
    errors = []
    
    # 1. Load Excel File
    try:
        xls = pd.ExcelFile(file)
    except Exception as e:
        return None, None, [f"Could not read the uploaded Excel file. Ensure it is a valid .xlsx file. Details: {str(e)}"]

    # 2. Check Sheet Names
    required_sheets = ["Resources", "Departments"]
    for sheet in required_sheets:
        if sheet not in xls.sheet_names:
            errors.append(f"Missing required sheet: '{sheet}'. Make sure the workbook has sheets named exactly 'Resources' and 'Departments'.")
    
    if errors:
        return None, None, errors

    # Load dataframes
    df_res = pd.read_excel(xls, sheet_name="Resources")
    df_dept = pd.read_excel(xls, sheet_name="Departments")

    # 3. Check Required Column Headers
    req_res_cols = ["Resource_ID", "Resource_Name", "Min_Days", "Max_Days", "Min_Hours", "Max_Hours", "Default_Absent_Days", "Custom_Absent_Dates"]
    req_dept_cols = ["Dept_ID", "Dept_Name", "Resource_Mapping_IDs", "Min_Dept_Hours", "Max_Dept_Hours"]

    missing_res_cols = [c for c in req_res_cols if c not in df_res.columns]
    if missing_res_cols:
        errors.append(f"Sheet 'Resources' is missing required columns: {', '.join(missing_res_cols)}")

    missing_dept_cols = [c for c in req_dept_cols if c not in df_dept.columns]
    if missing_dept_cols:
        errors.append(f"Sheet 'Departments' is missing required columns: {', '.join(missing_dept_cols)}")

    if errors:
        return None, None, errors

    # 4. Row-by-row data validation for Resources
    resource_ids = set()
    for idx, row in df_res.iterrows():
        row_num = idx + 2  # Excel row index (1-based, plus header row)
        
        # Resource_ID validation
        r_id = str(row["Resource_ID"]).strip() if pd.notna(row["Resource_ID"]) else ""
        if not r_id:
            errors.append(f"Sheet 'Resources', Row {row_num}: 'Resource_ID' cannot be empty.")
        elif r_id in resource_ids:
            errors.append(f"Sheet 'Resources', Row {row_num}: Duplicate 'Resource_ID' '{r_id}' found.")
        else:
            resource_ids.add(r_id)

        # Min/Max Days and Hours validation
        for col, min_or_max in [("Min_Days", "days"), ("Max_Days", "days"), ("Min_Hours", "hours"), ("Max_Hours", "hours")]:
            val = row[col]
            if pd.isna(val):
                errors.append(f"Sheet 'Resources', Row {row_num}: '{col}' is empty. It must be a positive integer.")
            else:
                try:
                    int_val = int(val)
                    if int_val < 0:
                        errors.append(f"Sheet 'Resources', Row {row_num}: '{col}' ({val}) cannot be negative.")
                except ValueError:
                    errors.append(f"Sheet 'Resources', Row {row_num}: '{col}' ({val}) must be an integer.")

        # If integer check passes, compare Min and Max
        try:
            if pd.notna(row["Min_Days"]) and pd.notna(row["Max_Days"]):
                if int(row["Min_Days"]) > int(row["Max_Days"]):
                    errors.append(f"Sheet 'Resources', Row {row_num}: 'Min_Days' cannot be greater than 'Max_Days'.")
            if pd.notna(row["Min_Hours"]) and pd.notna(row["Max_Hours"]):
                if int(row["Min_Hours"]) > int(row["Max_Hours"]):
                    errors.append(f"Sheet 'Resources', Row {row_num}: 'Min_Hours' cannot be greater than 'Max_Hours'.")
        except ValueError:
            pass  # Already reported above

        # Validate Custom_Absent_Dates format
        cust_dates = str(row["Custom_Absent_Dates"]).strip() if pd.notna(row["Custom_Absent_Dates"]) else ""
        if cust_dates:
            date_list = [d.strip() for d in cust_dates.split(",")]
            for date_str in date_list:
                try:
                    # Check format
                    datetime.datetime.strptime(date_str, "%Y-%m-%d")
                except ValueError:
                    errors.append(f"Sheet 'Resources', Row {row_num}: Custom absent date '{date_str}' has invalid format. Use 'YYYY-MM-DD'.")

    # 5. Row-by-row data validation for Departments
    dept_ids = set()
    for idx, row in df_dept.iterrows():
        row_num = idx + 2

        # Dept_ID validation
        d_id = str(row["Dept_ID"]).strip() if pd.notna(row["Dept_ID"]) else ""
        if not d_id:
            errors.append(f"Sheet 'Departments', Row {row_num}: 'Dept_ID' cannot be empty.")
        elif d_id in dept_ids:
            errors.append(f"Sheet 'Departments', Row {row_num}: Duplicate 'Dept_ID' '{d_id}' found.")
        else:
            dept_ids.add(d_id)

        # Min/Max Dept Hours validation
        for col in ["Min_Dept_Hours", "Max_Dept_Hours"]:
            val = row[col]
            if pd.isna(val):
                errors.append(f"Sheet 'Departments', Row {row_num}: '{col}' is empty. It must be a positive integer.")
            else:
                try:
                    int_val = int(val)
                    if int_val < 0:
                        errors.append(f"Sheet 'Departments', Row {row_num}: '{col}' ({val}) cannot be negative.")
                except ValueError:
                    errors.append(f"Sheet 'Departments', Row {row_num}: '{col}' ({val}) must be an integer.")

        try:
            if pd.notna(row["Min_Dept_Hours"]) and pd.notna(row["Max_Dept_Hours"]):
                if int(row["Min_Dept_Hours"]) > int(row["Max_Dept_Hours"]):
                    errors.append(f"Sheet 'Departments', Row {row_num}: 'Min_Dept_Hours' cannot be greater than 'Max_Dept_Hours'.")
        except ValueError:
            pass

        # Resource_Mapping_IDs check (must map to valid Resource_IDs in Resources sheet)
        mappings = str(row["Resource_Mapping_IDs"]).strip() if pd.notna(row["Resource_Mapping_IDs"]) else ""
        if mappings:
            mapped_ids = [m.strip() for m in mappings.split(",")]
            for m_id in mapped_ids:
                if m_id not in resource_ids:
                    errors.append(f"Sheet 'Departments', Row {row_num}: Resource ID '{m_id}' in 'Resource_Mapping_IDs' does not exist in 'Resources' sheet.")

    return df_res, df_dept, errors


# ----------------- UI Layout & Logic -----------------

# Page header
st.markdown("""
<div class="main-header">
    <h1>📅 Operational Resource Scheduler</h1>
    <p>Efficiently schedule resources, map department availability, and enforce constraint limits.</p>
</div>
""", unsafe_allow_html=True)

# Toggle guide in sidebar
show_how_to_use()

# Main area split into template download and file uploader
col1, col2 = st.columns([1, 2])

with col1:
    st.markdown("### 📥 1. Download Template")
    st.write("Start by downloading the pre-formatted Excel template. Make sure to keep the sheet names and columns exactly as they are.")
    
    template_bytes = generate_template()
    st.download_button(
        label="Download Excel Template",
        data=template_bytes,
        file_name="scheduler_template.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        help="Click to download the standard template containing Resources and Departments sheets."
    )

with col2:
    st.markdown("### 📤 2. Upload and Validate")
    
    uploaded_file = st.file_uploader(
        "Upload Excel Workbook (.xlsx)",
        type=["xlsx"],
        help="Upload the filled-in template workbook containing 'Resources' and 'Departments' sheets."
    )

    if uploaded_file is not None:
        with st.spinner("Parsing and validating workbook..."):
            df_res, df_dept, errors = validate_excel(uploaded_file)
            
        if errors:
            st.error("### ⚠️ Validation Failed")
            st.write("Please correct the following errors and re-upload:")
            for err in errors:
                st.markdown(f"- {err}")
        else:
            st.success("### ✅ Validation Successful!")
            st.balloons()
            
            # Display summary statistics in a premium grid
            st.markdown("### 📊 Dataset Summary")
            stat_col1, stat_col2 = st.columns(2)
            with stat_col1:
                st.metric("Total Resources Uploaded", len(df_res))
            with stat_col2:
                st.metric("Total Departments Configured", len(df_dept))
            
            # Interactive tab previews of uploaded data
            tab1, tab2 = st.tabs(["👥 Resources Preview", "🏢 Departments Preview"])
            with tab1:
                st.dataframe(df_res, use_container_width=True)
            with tab2:
                st.dataframe(df_dept, use_container_width=True)
