import io
import pandas as pd

def generate_template_excel():
    """
    Generates an Excel workbook template in memory with Resources and Departments sheets,
    each populated with a single placeholder/example row.
    Returns the Excel workbook as bytes.
    """
    # Sheet 1: Resources columns
    # Resource_ID, Resource_Name, Min_Days, Max_Days, Min_Hours, Max_Hours, Default_Absent_Days, Custom_Absent_Dates
    resources_data = {
        "Resource_ID": ["D001"],
        "Resource_Name": ["Dr. Smith"],
        "Min_Days": [15],
        "Max_Days": [22],
        "Min_Hours": [120.0],
        "Max_Hours": [180.0],
        "Default_Absent_Days": ["Saturday, Sunday"],
        "Custom_Absent_Dates": ["2026-07-04, 2026-07-14"]
    }
    
    # Sheet 2: Departments columns
    # Dept_ID, Dept_Name, Resource_Mapping_IDs, Min_Dept_Hours, Max_Dept_Hours
    departments_data = {
        "Dept_ID": ["DEP_CARDIO"],
        "Dept_Name": ["Cardiology"],
        "Resource_Mapping_IDs": ["D001"],
        "Min_Dept_Hours": [80.0],
        "Max_Dept_Hours": [200.0]
    }
    
    df_resources = pd.DataFrame(resources_data)
    df_departments = pd.DataFrame(departments_data)
    
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_resources.to_excel(writer, sheet_name="Resources", index=False)
        df_departments.to_excel(writer, sheet_name="Departments", index=False)
    
    return output.getvalue()
