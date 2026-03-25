import streamlit as st
import pandas as pd
import re
from io import BytesIO
from datetime import datetime
import calendar

# Page Configuration
st.set_page_config(page_title="Attendance Formatter", page_icon="📑", layout="wide")

def parse_attendance_file(file_content):

    # print("------------------------")
    # print(file_content[:500])  # Debug: Print the first 500 characters of the file
    lines = file_content.splitlines()
    
    # 1. Extract Period Information (Month/Year)
    start_date_str = ""
    for line in lines:
        if "Performance Register from" in line:
            match = re.search(r'(\d{2}/\d{2}/\d{4})', line)
            if match:
                start_date_str = match.group(1)
                break
    
    if not start_date_str:
        return None, "Output"

    base_date = datetime.strptime(start_date_str, "%d/%m/%Y")
    month_name = base_date.strftime("%B").upper()
    year_val = base_date.year
    month_val = base_date.month
    output_filename = f"Attendance_{month_name}_{year_val}.xlsx"

    data_records = []
    
    i = 0
    while i < len(lines):
        line = lines[i]
        
        # 2. Identify Employee Block and Extract Name/ID
        # Targets: PayCode... [ID] [ID] [NAME]
        if "PayCode, Card No." in line:
            # Regex captures the first ID and the Name before the next comma
            emp_match = re.search(r'Department\s+(\d+)\s+\d+\s+([^,]+)', line)

            # print(emp_match)  # Debug: Check if employee match is found
            
            if emp_match:
                emp_id = emp_match.group(1)
                emp_name = emp_match.group(2).strip()
                
                metrics = {
                    "In1": [], "Out1": [], "In2": [], "Out2": [], 
                    "Work": [], "Overtime": [], "Status": [], "Shift": []
                }
                
                # Scan next 12 lines for the daily metrics
                for j in range(1, 13):
                    if i + j >= len(lines): break
                    sub_line = lines[i + j]
                    
                    for label in metrics.keys():
                        if sub_line.strip().startswith(label):
                            # Parsing using fixed character positions for accuracy
                            row_vals = []
                            for day_idx in range(31):
                                start_pos = 11 + (day_idx * 7)
                                end_pos = start_pos + 7
                                val = sub_line[start_pos:end_pos].strip()
                                row_vals.append(val)
                            metrics[label] = row_vals
                
                # 3. Create daily records (YYYY-MM-DD format)
                num_days = calendar.monthrange(year_val, month_val)[1]
                for day in range(1, num_days + 1):
                    day_idx = day - 1
                    date_str = f"{year_val}-{month_val:02d}-{day:02d}"
                    
                    def get_metric(key):
                        vals = metrics.get(key, [])
                        return vals[day_idx] if day_idx < len(vals) else ""

                    # Exact Column Order as per your Format.xlsx
                    record = {
                        "ID No.": emp_id,
                        "Workmen": emp_name,
                        "Shift": get_metric("Shift"),
                        "Date": date_str,
                        "In1": get_metric("In1"),
                        "Out1": get_metric("Out1"),
                        "In2": get_metric("In2"),
                        "Out2": get_metric("Out2"),
                        "Work": get_metric("Work"),
                        "Overtime": get_metric("Overtime"),
                        "Status": get_metric("Status")
                    }
                    data_records.append(record)
                
                i += 9 # Skip processed lines
        i += 1
        
    df = pd.DataFrame(data_records)
    
    # Final column order verification
    column_order = ["ID No.", "Workmen", "Shift", "Date", "In1", "Out1", "In2", "Out2", "Work", "Overtime", "Status"]
    if not df.empty:
        df = df[column_order]
        
    return df, output_filename

# --- Streamlit UI ---
st.title("📊 Attendance Data Formatter")

uploaded_file = st.file_uploader("Upload Attendance Report (TXT)", type=['txt'])

if uploaded_file:
    content = uploaded_file.getvalue().decode("utf-8")
    df, out_name = parse_attendance_file(content)
    
    if df is not None and not df.empty:
        st.success(f"Processing complete for: {out_name}")
        
        # FIXED: use_container_width=True for the "Beautiful UI" look 
        # width='stretch' is also supported in the latest versions
        st.subheader("Data Preview")
        # st.dataframe(df.head(20), use_container_width=True) 
        st.dataframe(df.head(20), width='stretch') 
        
        # Excel Generation
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Attendance')
        
        st.download_button(
            label="📥 Download Formatted Excel",
            data=output.getvalue(),
            file_name=out_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        st.error("Could not parse data. Please check the file format.")