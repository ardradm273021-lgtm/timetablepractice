import pandas as pd
import datetime
import re

def validate_excel_workbook(file_bytes):
    """
    Validates the uploaded Excel workbook.
    Returns:
        (is_valid, errors, data)
        - is_valid: bool
        - errors: list of dicts with {"sheet", "row", "column", "message"}
        - data: dict of DataFrames {"Resources": df_res, "Departments": df_dept} if valid, else None
    """
    errors = []
    
    try:
        xls = pd.ExcelFile(file_bytes, engine="openpyxl")
    except Exception as e:
        errors.append({
            "sheet": "Workbook",
            "row": "N/A",
            "column": "N/A",
            "message": f"Unable to read Excel workbook: {str(e)}"
        })
        return False, errors, None

    # Sheet verification
    required_sheets = ["Resources", "Departments"]
    for sheet in required_sheets:
        if sheet not in xls.sheet_names:
            errors.append({
                "sheet": "Workbook",
                "row": "N/A",
                "column": "N/A",
                "message": f"Missing required sheet: '{sheet}'"
            })
    
    if errors:
        return False, errors, None

    # Load sheets
    try:
        df_res = pd.read_excel(xls, sheet_name="Resources")
        df_dept = pd.read_excel(xls, sheet_name="Departments")
    except Exception as e:
        errors.append({
            "sheet": "Workbook",
            "row": "N/A",
            "column": "N/A",
            "message": f"Error loading sheets: {str(e)}"
        })
        return False, errors, None

    # Column/Header Verification
    res_required_cols = [
        "Resource_ID", "Resource_Name", "Min_Days", "Max_Days", 
        "Min_Hours", "Max_Hours", "Default_Absent_Days", "Custom_Absent_Dates"
    ]
    dept_required_cols = [
        "Dept_ID", "Dept_Name", "Resource_Mapping_IDs", "Min_Dept_Hours", "Max_Dept_Hours"
    ]

    for col in res_required_cols:
        if col not in df_res.columns:
            errors.append({
                "sheet": "Resources",
                "row": "Header",
                "column": col,
                "message": f"Missing required column header: '{col}'"
            })
            
    for col in dept_required_cols:
        if col not in df_dept.columns:
            errors.append({
                "sheet": "Departments",
                "row": "Header",
                "column": col,
                "message": f"Missing required column header: '{col}'"
            })

    if errors:
        return False, errors, None

    # Helper function for pandas cell cleaning
    def clean_val(val):
        if pd.isna(val):
            return None
        return str(val).strip()

    # Resource checks
    resource_ids = set()
    for idx, row in df_res.iterrows():
        excel_row_num = idx + 2 # Header is row 1, 0-indexed row is excel row 2
        
        # ID check
        r_id = clean_val(row["Resource_ID"])
        if not r_id:
            errors.append({
                "sheet": "Resources",
                "row": excel_row_num,
                "column": "Resource_ID",
                "message": "Resource_ID cannot be empty."
            })
        elif r_id in resource_ids:
            errors.append({
                "sheet": "Resources",
                "row": excel_row_num,
                "column": "Resource_ID",
                "message": f"Duplicate Resource_ID '{r_id}' found."
            })
        else:
            resource_ids.add(r_id)

        # Name check
        r_name = clean_val(row["Resource_Name"])
        if not r_name:
            errors.append({
                "sheet": "Resources",
                "row": excel_row_num,
                "column": "Resource_Name",
                "message": "Resource_Name cannot be empty."
            })

        # Numeric Day bounds
        min_days_val = row["Min_Days"]
        max_days_val = row["Max_Days"]
        
        try:
            min_days = int(min_days_val) if not pd.isna(min_days_val) else None
            if min_days is None or min_days < 0:
                raise ValueError()
        except:
            errors.append({
                "sheet": "Resources",
                "row": excel_row_num,
                "column": "Min_Days",
                "message": f"Min_Days must be a non-negative integer. Found: '{min_days_val}'"
            })
            min_days = None

        try:
            max_days = int(max_days_val) if not pd.isna(max_days_val) else None
            if max_days is None or max_days < 0:
                raise ValueError()
        except:
            errors.append({
                "sheet": "Resources",
                "row": excel_row_num,
                "column": "Max_Days",
                "message": f"Max_Days must be a non-negative integer. Found: '{max_days_val}'"
            })
            max_days = None

        if min_days is not None and max_days is not None:
            if min_days > max_days:
                errors.append({
                    "sheet": "Resources",
                    "row": excel_row_num,
                    "column": "Min_Days & Max_Days",
                    "message": f"Min_Days ({min_days}) cannot be greater than Max_Days ({max_days})."
                })

        # Numeric Hour bounds
        min_hours_val = row["Min_Hours"]
        max_hours_val = row["Max_Hours"]

        try:
            min_hours = float(min_hours_val) if not pd.isna(min_hours_val) else None
            if min_hours is None or min_hours < 0:
                raise ValueError()
        except:
            errors.append({
                "sheet": "Resources",
                "row": excel_row_num,
                "column": "Min_Hours",
                "message": f"Min_Hours must be a non-negative number. Found: '{min_hours_val}'"
            })
            min_hours = None

        try:
            max_hours = float(max_hours_val) if not pd.isna(max_hours_val) else None
            if max_hours is None or max_hours < 0:
                raise ValueError()
        except:
            errors.append({
                "sheet": "Resources",
                "row": excel_row_num,
                "column": "Max_Hours",
                "message": f"Max_Hours must be a non-negative number. Found: '{max_hours_val}'"
            })
            max_hours = None

        if min_hours is not None and max_hours is not None:
            if min_hours > max_hours:
                errors.append({
                    "sheet": "Resources",
                    "row": excel_row_num,
                    "column": "Min_Hours & Max_Hours",
                    "message": f"Min_Hours ({min_hours}) cannot be greater than Max_Hours ({max_hours})."
                })

        # Custom Absent Dates Validation
        custom_abs_val = clean_val(row["Custom_Absent_Dates"])
        if custom_abs_val:
            dates = [d.strip() for d in custom_abs_val.split(",") if d.strip()]
            for date_str in dates:
                try:
                    datetime.datetime.strptime(date_str, "%Y-%m-%d")
                except ValueError:
                    errors.append({
                        "sheet": "Resources",
                        "row": excel_row_num,
                        "column": "Custom_Absent_Dates",
                        "message": f"Invalid date format '{date_str}'. Dates must be YYYY-MM-DD."
                    })

    # Department checks
    dept_ids = set()
    for idx, row in df_dept.iterrows():
        excel_row_num = idx + 2
        
        # ID check
        d_id = clean_val(row["Dept_ID"])
        if not d_id:
            errors.append({
                "sheet": "Departments",
                "row": excel_row_num,
                "column": "Dept_ID",
                "message": "Dept_ID cannot be empty."
            })
        elif d_id in dept_ids:
            errors.append({
                "sheet": "Departments",
                "row": excel_row_num,
                "column": "Dept_ID",
                "message": f"Duplicate Dept_ID '{d_id}' found."
            })
        else:
            dept_ids.add(d_id)

        # Name check
        d_name = clean_val(row["Dept_Name"])
        if not d_name:
            errors.append({
                "sheet": "Departments",
                "row": excel_row_num,
                "column": "Dept_Name",
                "message": "Dept_Name cannot be empty."
            })

        # Min/Max Dept Hours
        min_dept_val = row["Min_Dept_Hours"]
        max_dept_val = row["Max_Dept_Hours"]

        try:
            min_dept_hours = float(min_dept_val) if not pd.isna(min_dept_val) else None
            if min_dept_hours is None or min_dept_hours < 0:
                raise ValueError()
        except:
            errors.append({
                "sheet": "Departments",
                "row": excel_row_num,
                "column": "Min_Dept_Hours",
                "message": f"Min_Dept_Hours must be a non-negative number. Found: '{min_dept_val}'"
            })
            min_dept_hours = None

        try:
            max_dept_hours = float(max_dept_val) if not pd.isna(max_dept_val) else None
            if max_dept_hours is None or max_dept_hours < 0:
                raise ValueError()
        except:
            errors.append({
                "sheet": "Departments",
                "row": excel_row_num,
                "column": "Max_Dept_Hours",
                "message": f"Max_Dept_Hours must be a non-negative number. Found: '{max_dept_val}'"
            })
            max_dept_hours = None

        if min_dept_hours is not None and max_dept_hours is not None:
            if min_dept_hours > max_dept_hours:
                errors.append({
                    "sheet": "Departments",
                    "row": excel_row_num,
                    "column": "Min_Dept_Hours & Max_Dept_Hours",
                    "message": f"Min_Dept_Hours ({min_dept_hours}) cannot be greater than Max_Dept_Hours ({max_dept_hours})."
                })

        # Resource Mapping check
        res_mapping_val = clean_val(row["Resource_Mapping_IDs"])
        if not res_mapping_val:
            errors.append({
                "sheet": "Departments",
                "row": excel_row_num,
                "column": "Resource_Mapping_IDs",
                "message": "Resource_Mapping_IDs cannot be empty. Department must map to at least one resource."
            })
        else:
            mapped_ids = [m.strip() for m in res_mapping_val.split(",") if m.strip()]
            for m_id in mapped_ids:
                if m_id not in resource_ids:
                    errors.append({
                        "sheet": "Departments",
                        "row": excel_row_num,
                        "column": "Resource_Mapping_IDs",
                        "message": f"Resource ID '{m_id}' mapped in department does not exist in Resources sheet."
                    })

    if errors:
        return False, errors, None

    return True, [], {"Resources": df_res, "Departments": df_dept}
