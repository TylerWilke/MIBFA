
import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
import io
import tempfile
import os
from datetime import datetime
import re
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors

st.set_page_config(page_title="MIBFA Report", layout="wide")

# Custom CSS for enhanced cosmetics
st.markdown("""
<style>
    .stApp {
        background-color: #f0f2f6;
        color: #333333;
    }
    .main-header {
        text-align: center;
        color: #2c3e50;
        font-family: 'Arial', sans-serif;
        font-size: 3rem;
        font-weight: bold;
        margin-bottom: 0.5rem;
        text-shadow: 2px 2px 4px rgba(0,0,0,0.1);
    }
    .sub-header {
        text-align: center;
        color: #34495e;
        font-family: 'Arial', sans-serif;
        font-size: 1.2rem;
        margin-top: 0;
    }
    .stSubheader {
        color: #34495e;
        font-family: 'Arial', sans-serif;
    }
    .stButton > button {
        background-color: #3498db;
        color: white;
        border-radius: 5px;
        border: none;
        padding: 10px 20px;
        font-weight: bold;
    }
    .stButton > button:hover {
        background-color: #2980b9;
    }
    .stDownloadButton > button {
        background-color: #2c3e50;
        color: white;
        border-radius: 8px;
        border: none;
        padding: 12px 24px;
        font-weight: bold;
        font-size: 16px;
        box-shadow: 0 4px 6px rgba(0,0,0,0.1);
        width: 100%;
        height: 50px;
        display: flex;
        align-items: center;
        justify-content: center;
    }
    .stDownloadButton > button:hover {
        background-color: #34495e;
        box-shadow: 0 6px 8px rgba(0,0,0,0.15);
        transform: translateY(-1px);
    }
    .stDownloadButton > button:active {
        transform: translateY(0);
    }
    .stFileUploader {
        border: 2px dashed #bdc3c7;
        padding: 20px;
        border-radius: 10px;
        background-color: white;
    }
    .stFileUploader label {
        font-size: 18px !important;
        font-weight: bold !important;
        color: #2c3e50 !important;
    }
    .stSuccess {
        background-color: #dff0d8;
        color: #3c763d;
        border: 1px solid #d6e9c6;
        padding: 10px;
        border-radius: 5px;
    }
    .stError {
        background-color: #f2dede;
        color: #a94442;
        border: 1px solid #ebccd1;
        padding: 10px;
        border-radius: 5px;
    }
    .stWarning {
        background-color: #fcf8e3;
        color: #8a6d3b;
        border: 1px solid #faebcc;
        padding: 10px;
        border-radius: 5px;
    }
    .report-table {
        border-collapse: collapse;
        width: 100%;
    }
    .report-table th, .report-table td {
        border: 1px solid #ddd;
        padding: 8px;
        text-align: left;
    }
    .report-table th {
        background-color: #f2f2f2;
        font-weight: bold;
    }
    .how-to-step {
        background-color: white;
        padding: 10px;
        margin: 5px 0;
        border-left: 4px solid #3498db;
        border-radius: 5px;
    }
</style>
""", unsafe_allow_html=True)

# Centered Header
st.markdown("""
<div class="main-header">
    📄 MIBFA Contributions Extract Tool
</div>
<div class="sub-header">
    Automated Report Generation for Payroll Contributions
</div>
""", unsafe_allow_html=True)

# How-to Section
with st.expander("📖 How to Use This Tool", expanded=False):
    st.markdown("""
    ### Step-by-Step Guide
    """)
    steps = [
        "1. Open Mirror payroll system.",
        "2. Log into the database you would like to pull the information from.",
        "3. Click 'Payroll Reports and Electronic Payments'.",
        "4. Select the 1st and the last day of the month you would like to pull.",
        "5. Ensure you are on page 1.",
        "6. Ensure the box is ticked for 'Show Hours and Rates'.",
        "7. Ensure the box is ticked for 'HR custom reports' and select 'Personal Particulars'.",
        "8. Click Transaction Analysis (To pull the Transaction Analysis).",
        "9. Save the transaction Analysis and close it.",
        "10. Repeat step 1-9 for the Second Mirror Database.",
        "11. Upload the Rham W on Rham M to the upload buttons below. (Please ensure the files are closed). This will also not work if the date ranges are not the same for both databases.",
        "12. Click the 'MIBFA - Submission -File' button to download the submission file.",
        "13. Save the file onto your PC.",
        "14. Log onto MIBFA and select the period (month) you would like to upload.",
        "15. Find the Mibfa Submission file you saved onto your pc and click upload. (Ensure the file is closed).",
        "16. Click save and go into your Mibfa return.",
        "17. Agree Totals and employee count to the summary PDF and database to ensure accuracy.",
        "18. If not worked; Ensure the ID numbers and the  Date of birth and the employment dates are all in the correct format and are included in the Mibfa Submission file."
    ]
    for step in steps:
        st.markdown(f'<div class="how-to-step">{step}</div>', unsafe_allow_html=True)

# File uploaders in columns for better layout
col1, col2 = st.columns(2)
with col1:
    rham_w_file = st.file_uploader("Upload Rham W Excel file", type=["xlsx"], key="rham_w")
with col2:
    rham_m_file = st.file_uploader("Upload Rham M Excel file", type=["xlsx"], key="rham_m")

# Define column order for the output
desired_column_order = [
    "ID Number",
    "Emp No.",
    "Shifts",
    "Normal hours",
    "MIBFA Dispute Resolution Levies",
    "MIBFA - Dispute Resolution Levy",
    "MEIBC Levy",
    "MEIBC Bargaining Levy",
    "Sick Pay Fund",
    "Sick Pay Fund.1",
    "Provident Fund",
    "Provident Fund.1"
]
# Column mapping from Rham M to Rham W
column_mapping = {
    "ID Number": "ID Number",
    "Emp No.": "Emp No.",
    "Normal hours": "Normal hours",
    "MIBFA Dispute Resolution Levies": "MIBFA Dispute Resolution Levies",
    "MIBFA Dispute Resolution Levies.1": "MIBFA - Dispute Resolution Levy",
    "MIBFA Administration Levies": "MEIBC Levy",
    "MIBFA Administration Levies.1": "MEIBC Bargaining Levy",
    "MIBFA Sick Pay Fund": "Sick Pay Fund",
    "MIBFA Sick Pay Fund.1": "Sick Pay Fund.1",
    "MIBFA Provident Fund": "Provident Fund",
    "MIBFA Provident Fund.1": "Provident Fund.1"
}
# Default employee number order
default_emp_no_order = [
   "A498", "A466", "RH310", "A469", "A545", "A524", "RH336", "A542", "A497", "A510",
    "A528", "A513", "A541", "A534", "A543", "A514", "A547", "A552", "A549", "A548",
    "A531", "A530", "A546", "RH323", "A536", "A551", "RH325", "RH322", "RH324", "RH326",
    "RH329", "RH239", "RH258", "RH299", "RH164", "RH017", "RH304", "RH152", "A470", "A363",
    "A378", "RH166", "26", "A430", "A135", "RH340", "A518", "A439", "RH269", "RH346", "29",
    "A165", "A414", "RH234", "RH036", "A471", "RH339", "A421", "A396", "A187", "RH024",
    "RH316", "A523", "A159", "A379", "A442", "RH268", "RH025", "RH224", "A435", "A377",
    "A407", "A415", "39", "RH222", "RH151", "81", "RH309", "A503", "RH305", "A163",
    "A416", "A108", "A337", "RH002", "RH335", "RH104", "A512", "RH229", "A434", "A418",
    "RH157", "A172", "A481", "RH062", "RH999", "A406", "RH071", "A191", "A410", "A140",
    "A186", "A521", "RH338", "A364", "A109", "RH301", "RH060", "A119", "A489", "RH284",
    "A403", "RH333", "RH290", "RH228", "A447", "RH402", "52", "A484", "A203", "A117",
    "A196", "A454", "A405", "RH231", "A450", "RH286", "A540", "RH288", "A532", "A436",
    "RH313", "A507", "A304", "A357", "RH247", "A438", "A340", "A479", "A335", "A517",
    "A130", "RH314", "A411", "0", "A515", "A419", "A303", "RH331", "A519", "RH267",
    "RH256", "A539", "RH341", "RH320", "A368", "A511", "A550", "A458", "A520", "RH266",
    "A420", "RH334", "RH337", "RH328", "RH327", "RH343", "RH332", "A483", "A529", "A499",
    "RH345", "RH225", "A522", "RH342", "RH344", "RH307"
]

def get_columns_in_order(df_columns, column_order, mapping=None):
    selected = []
    used = set()
    for name in column_order:
        if name == "Shifts":
            selected.append(name)
            continue
        if mapping:
            rham_m_name = next((k for k, v in mapping.items() if v == name), None)
            if rham_m_name:
                found = [col for col in df_columns if rham_m_name in col and col not in used]
                if found:
                    selected.append(found[0])
                    used.add(found[0])
                else:
                    selected.append(None)
            else:
                selected.append(None)
        else:
            found = [col for col in df_columns if name in col and col not in used]
            if found:
                selected.append(found[0])
                used.add(found[0])
            else:
                selected.append(None)
    return selected

def extract_report_period(a5_value):
    match = re.search(r"Report Period: \d{2}-\w{3}-\d{4} to \d{2}-\w{3}-\d{4}", a5_value)
    if match:
        return match.group(0)
    return f"Report Period: {datetime(2025, 10, 1).strftime('%d-%b-%Y')} to {datetime(2025, 10, 31).strftime('%d-%b-%Y')}"

def extract_dob_from_id(id_number):
    """
    Extract Date of Birth (YYYYMMDD) from South African ID number.
    """
    try:
        id_str = str(id_number).zfill(13)
        if len(id_str) == 13 and id_str.isdigit():
            yy = int(id_str[0:2])
            mm = int(id_str[2:4])
            dd = int(id_str[4:6])
            # Determine century: assuming IDs after 1994, YY < 25 is 2000s, else 1900s
            year = 2000 + yy if yy < 25 else 1900 + yy
            dob = f"{year:04d}{mm:02d}{dd:02d}"
            return dob
    except (ValueError, IndexError):
        pass
    return None

def apply_excel_styles(df, present_emp_nos, summary_data, report_period, rham_w_a5, rham_m_a5, emp201_data, total_employees, scheduled_employees, non_scheduled_employees, emp_no_order):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Combined Data"
    # Write title and metadata
    ws['A1'] = "MIBFA - Contributions summary"
    ws['A2'] = report_period
    ws['A3'] = "(This report has been automatically generated without Human intervention)"
    ws['A1'].font = Font(bold=True, size=12)
    ws['A2'].font = Font(bold=True)
    ws['A3'].font = Font(italic=True)
    ws.merge_cells('A1:L1')
    ws.merge_cells('A2:L2')
    ws.merge_cells('A3:L3')
    # Write headers
    headers = df.columns.tolist()
    ws.append(headers)
    # Write data with formula for Shifts
    last_data_row = 4 + len(df) - 1 # Row before Total row
    for row_idx, row in enumerate(df.itertuples(index=False), start=5):
        for col_idx, value in enumerate(row, start=1):
            if headers[col_idx-1] == "Shifts":
                if row[0] == "Total":
                    ws.cell(row=row_idx, column=col_idx).value = f"=SUM(C5:C{last_data_row})"
                else:
                    ws.cell(row=row_idx, column=col_idx).value = f"=IF(L{row_idx}=0,0,ROUND((D{row_idx}/40*5),0))"
            else:
                ws.cell(row=row_idx, column=col_idx).value = value
    # Apply styles
    red_fill = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")
    blue_fill = PatternFill(start_color="9999FF", end_color="9999FF", fill_type="solid")
    grey_fill = PatternFill(start_color="EEEEEE", end_color="EEEEEE", fill_type="solid")
    black_font = Font(color="000000", bold=True)
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    # Apply borders and styles to all cells in the main table
    for row in ws.iter_rows(min_row=4, max_row=last_data_row+1, min_col=1, max_col=len(headers)):
        for cell in row:
            cell.border = thin_border
            if row[0].row == 4: # Header row
                cell.font = black_font
                cell.fill = grey_fill
            elif cell.row == ws.max_row and ws.cell(row=ws.max_row, column=1).value == "Total": # Total row
                cell.font = black_font
                cell.fill = grey_fill
    # Apply employee number styling (now column B for Emp No.)
    for row in ws.iter_rows(min_row=5, max_row=last_data_row, min_col=2, max_col=2):
        emp_no = row[0].value
        if emp_no != "Total":
            row[0].font = Font(color="000000")
            if emp_no in emp_no_order and emp_no not in present_emp_nos:
                row[0].fill = red_fill
            elif emp_no not in emp_no_order and emp_no != "Total":
                row[0].fill = blue_fill
    # Add two blank rows after the main table
    ws.append([""]) # First blank row
    ws.append([""]) # Second blank row
    # Add Employee Counts section
    ws.append(["Employee Counts"])
    ws.cell(row=ws.max_row, column=1).font = black_font
    ws.cell(row=ws.max_row, column=1).fill = grey_fill
    ws.merge_cells(f'A{ws.max_row}:L{ws.max_row}')
    count_rows = [
        ("Total Employees (paid dispute levies)", total_employees),
        ("Scheduled Employees (with pension contribution)", scheduled_employees),
        ("Non-Scheduled Employees", non_scheduled_employees)
    ]
    for label, value in count_rows:
        ws.append([label, value])
        row = ws.max_row
        for col in [1, 2]:
            cell = ws.cell(row=row, column=col)
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="left" if col == 1 else "right")
    # Add two blank rows after Employee Counts
    ws.append([""]) # First blank row
    ws.append([""]) # Second blank row
    # Add MIBFA summary section
    ws.append([report_period])
    ws.cell(row=ws.max_row, column=1).font = black_font
    ws.cell(row=ws.max_row, column=1).fill = grey_fill
    ws.merge_cells(f'A{ws.max_row}:L{ws.max_row}')
    summary_rows = [
        ("Dispute - Comp Co.", summary_data["barging_comp_co"]),
        ("Dispute - Emp", summary_data["barging_emp"]),
        ("Admin Levy - Comp Co.", summary_data["dispute_comp_co"]),
        ("Admin Levy - Emp", summary_data["dispute_emp"]),
        ("METAL AND ENGINEERING INDUSTRIES BARGAINING COUNCIL LEVIES", summary_data["total_barging_dispute"]),
        ("Sick - Comp Co.", summary_data["sick_comp_co"]),
        ("Sick - Emp", summary_data["sick_emp"]),
        ("METAL AND ENGINEERING INDUSTRIES BARGAINING COUNCIL SICK PAY FUND CONTRIBUTIONS", summary_data["total_sick"]),
        ("Pension - Comp Co.", summary_data["pension_comp_co"]),
        ("Pension - Emp", summary_data["pension_emp"]),
        ("METAL INDUSTRIES PROVIDENT FUND CONTRIBUTIONS", summary_data["total_pension"]),
        ("Total of MIBFA contributions", summary_data["total_all"])
    ]
    for label, value in summary_rows:
        ws.append([label, f"{value:.2f}"])
        row = ws.max_row
        for col in [1, 2]:
            cell = ws.cell(row=row, column=col)
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="left" if col == 1 else "right")
            if "LEVIES" in label or "CONTRIBUTIONS" in label or "Total of MIBFA" in label:
                cell.font = black_font
                cell.fill = grey_fill
                ws.cell(row=row, column=2).font = black_font
    # Add two blank rows after MIBFA summary
    ws.append([""]) # First blank row
    ws.append([""]) # Second blank row
    # Add Rham W and Rham M A5 values and match check (Period Check)
    rham_w_row = ws.max_row + 1
    ws.append([f"Rham W: {rham_w_a5}"])
    ws.cell(row=ws.max_row, column=1).border = thin_border
    rham_m_row = ws.max_row + 1
    ws.append([f"Rham M: {rham_m_a5}"])
    ws.cell(row=ws.max_row, column=1).border = thin_border
    ws.append(["Match Check", f"=IF(RIGHT(A{rham_w_row},10)=RIGHT(A{rham_m_row},10), \"Match\", \"No Match\")"])
    ws.cell(row=ws.max_row, column=1).border = thin_border
    ws.cell(row=ws.max_row, column=2).border = thin_border
    # Add two blank rows after Period Check
    ws.append([""]) # First blank row
    ws.append([""]) # Second blank row
    # Add EMP201 Summary with cosmetic look and feel
    # PAYE section
    ws.append(["PAYE - MTC: Rham W", f"{emp201_data['paye_w']:.2f}"])
    ws.cell(row=ws.max_row, column=1).border = thin_border
    ws.cell(row=ws.max_row, column=2).border = thin_border
    ws.cell(row=ws.max_row, column=2).alignment = Alignment(horizontal="right")
    ws.append(["PAYE - MTC: Rham M", f"{emp201_data['paye_m']:.2f}"])
    ws.cell(row=ws.max_row, column=1).border = thin_border
    ws.cell(row=ws.max_row, column=2).border = thin_border
    ws.cell(row=ws.max_row, column=2).alignment = Alignment(horizontal="right")
    ws.append(["Total PAYE", f"{emp201_data['total_paye']:.2f}"])
    ws.cell(row=ws.max_row, column=1).border = thin_border
    ws.cell(row=ws.max_row, column=2).border = thin_border
    ws.cell(row=ws.max_row, column=1).font = black_font
    ws.cell(row=ws.max_row, column=1).fill = grey_fill
    ws.cell(row=ws.max_row, column=2).font = black_font
    ws.cell(row=ws.max_row, column=2).fill = grey_fill
    ws.cell(row=ws.max_row, column=2).alignment = Alignment(horizontal="right")
    ws.append([""]) # Blank row within EMP201
    # UIF section
    ws.append(["UIF: Rham W", f"{emp201_data['uif_w']:.2f}"])
    ws.cell(row=ws.max_row, column=1).border = thin_border
    ws.cell(row=ws.max_row, column=2).border = thin_border
    ws.cell(row=ws.max_row, column=2).alignment = Alignment(horizontal="right")
    ws.append(["UIF: Rham M", f"{emp201_data['uif_m']:.2f}"])
    ws.cell(row=ws.max_row, column=1).border = thin_border
    ws.cell(row=ws.max_row, column=2).border = thin_border
    ws.cell(row=ws.max_row, column=2).alignment = Alignment(horizontal="right")
    ws.append(["Total UIF", f"{emp201_data['total_uif']:.2f}"])
    ws.cell(row=ws.max_row, column=1).border = thin_border
    ws.cell(row=ws.max_row, column=2).border = thin_border
    ws.cell(row=ws.max_row, column=1).font = black_font
    ws.cell(row=ws.max_row, column=1).fill = grey_fill
    ws.cell(row=ws.max_row, column=2).font = black_font
    ws.cell(row=ws.max_row, column=2).fill = grey_fill
    ws.cell(row=ws.max_row, column=2).alignment = Alignment(horizontal="right")
    ws.append([""]) # Blank row within EMP201
    # SDL section
    ws.append(["SDL: Rham W", f"{emp201_data['sdl_w']:.2f}"])
    ws.cell(row=ws.max_row, column=1).border = thin_border
    ws.cell(row=ws.max_row, column=2).border = thin_border
    ws.cell(row=ws.max_row, column=2).alignment = Alignment(horizontal="right")
    ws.append(["SDL: Rham M", f"{emp201_data['sdl_m']:.2f}"])
    ws.cell(row=ws.max_row, column=1).border = thin_border
    ws.cell(row=ws.max_row, column=2).border = thin_border
    ws.cell(row=ws.max_row, column=2).alignment = Alignment(horizontal="right")
    ws.append(["Total SDL", f"{emp201_data['total_sdl']:.2f}"])
    ws.cell(row=ws.max_row, column=1).border = thin_border
    ws.cell(row=ws.max_row, column=2).border = thin_border
    ws.cell(row=ws.max_row, column=1).font = black_font
    ws.cell(row=ws.max_row, column=1).fill = grey_fill
    ws.cell(row=ws.max_row, column=2).font = black_font
    ws.cell(row=ws.max_row, column=2).fill = grey_fill
    ws.cell(row=ws.max_row, column=2).alignment = Alignment(horizontal="right")
    ws.append([""]) # Blank row within EMP201
    # Total EMP201 section
    ws.append(["Total EMP201", f"{emp201_data['total_emp201']:.2f}"])
    ws.cell(row=ws.max_row, column=1).border = thin_border
    ws.cell(row=ws.max_row, column=2).border = thin_border
    ws.cell(row=ws.max_row, column=1).font = black_font
    ws.cell(row=ws.max_row, column=1).fill = grey_fill
    ws.cell(row=ws.max_row, column=2).font = black_font
    ws.cell(row=ws.max_row, column=2).fill = grey_fill
    ws.cell(row=ws.max_row, column=2).alignment = Alignment(horizontal="right")
    # Add two blank rows after EMP201 Summary
    ws.append([""]) # First blank row
    ws.append([""]) # Second blank row
    # GIWUSA Total
    ws.append(["GIWUSA Total (Union fees)", f"{emp201_data['total_giwusa']:.2f}"])
    ws.cell(row=ws.max_row, column=1).border = thin_border
    ws.cell(row=ws.max_row, column=2).border = thin_border
    ws.cell(row=ws.max_row, column=2).alignment = Alignment(horizontal="right")
    # Adjust column widths
    ws.column_dimensions['A'].width = 20
    ws.column_dimensions['B'].width = 15
    for col in 'CDEFGHIJKL':
        ws.column_dimensions[col].width = 15
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer

def generate_new_template_excel(df_w_renamed, df_m_renamed, report_period, surname_col=None, initials_col=None, employment_date_col=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    # Define the template headers all in row 1
    template_headers = {
        'A1': 'Identity No.',
        'B1': 'Employee Works Number',
        'C1': 'Member Surname And Initials',
        'D1': 'Date Of Birth YYYYMMDD',
        'E1': 'Date Of Engagement YYYYMMDD',
        'F1': 'Discharges/ Resignations During Period YYYYMMDD',
        'G1': 'Pension Contribution Employee',
        'H1': 'Pension Contribution Employer',
        'I1': 'Provident Contribution Employee',
        'J1': 'Provident Contribution Employer',
        'K1': 'Voluntary Pension Employee',
        'L1': 'Voluntary Pension Employer',
        'M1': 'Voluntary Provident Employee',
        'N1': 'Voluntary Provident Employer',
        'O1': 'Sick Pay Employee ',
        'P1': 'Administration Levy',
        'Q1': 'Dispute Resolution Levy',
        'R1': 'Technological Fund Levy Seifsa Firms Only',
        'S1': 'Voluntary Bargaining Council Leave Enhancement Pay',
        'T1': 'Shifts Worked',
        'U1': 'Trade Union Code No'
    }
    # Write headers to row 1
    for cell_ref, header_text in template_headers.items():
        cell = ws[cell_ref]
        cell.value = header_text
        cell.font = Font(bold=True)
    # Data starts from row 2
    data_start_row = 2
    # Map existing columns to template columns
    col_mapping_to_template = {
        'ID Number': 'A', # Identity No.
        'Emp No.': 'B', # Employee Works Number
        'Shifts': 'T', # Shifts Worked
        'Pension - Emp': 'G', # Pension Contribution Employee
        'Pension - Comp Co.': 'H', # Pension Contribution Employer
        'Sick - Emp': 'O', # Sick Pay Employee
        'Admin Levy - Comp Co.': 'P', # Administration Levy (assuming company)
        'Dispute - Comp Co.': 'Q', # Dispute Resolution Levy (company)
        # Add more as needed, e.g., if there are provident specifics
    }
    # Prepare employee data (RHAM W top to bottom, then RHAM M top to bottom)
    employee_data = pd.concat([df_w_renamed, df_m_renamed], ignore_index=True)
    # Remove any fully empty rows to eliminate spaces
    employee_data = employee_data.dropna(how='all')
    employee_data = employee_data[employee_data["Emp No."].notna() & (employee_data["Emp No."] != "")]
    # Remove duplicates if any
    employee_data = employee_data.drop_duplicates(subset=['Emp No.'])
    # Populate data rows starting from row 2
    for idx, row in employee_data.iterrows():
        current_row = data_start_row + idx
        for df_col, template_col in col_mapping_to_template.items():
            if df_col in row.index:
                value = row[df_col]
                if pd.notna(value):
                    ws[f'{template_col}{current_row}'] = value
        # Extract DOB from ID Number and populate column D
        id_value = row.get('ID Number', None)
        if pd.notna(id_value) and id_value:
            dob = extract_dob_from_id(id_value)
            if dob:
                ws[f'D{current_row}'] = dob
        # Populate Date Of Engagement in column E
        if employment_date_col:
            emp_date = row.get(employment_date_col, None)
            if pd.notna(emp_date) and emp_date:
                try:
                    dt = pd.to_datetime(emp_date)
                    formatted_date = dt.strftime('%Y%m%d')
                    ws[f'E{current_row}'] = formatted_date
                except ValueError:
                    pass
        # Populate Member Surname And Initials in column C
        if surname_col and initials_col:
            surname = row.get(surname_col, '')
            initials = row.get(initials_col, '')
            if pd.notna(surname) and pd.notna(initials):
                member_name = f"{str(surname).strip()} {str(initials).strip()}".strip()
                if member_name:
                    ws[f'C{current_row}'] = member_name
    # Style the headers
    bold_font = Font(bold=True)
    grey_fill = PatternFill(start_color="EEEEEE", end_color="EEEEEE", fill_type="solid")
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    # Apply styles to header cells in row 1
    for col in range(1, 22): # A to U
        cell = ws.cell(row=1, column=col)
        cell.font = bold_font
        cell.fill = grey_fill
        cell.border = thin_border
    # Adjust column widths
    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 25
    ws.column_dimensions['D'].width = 15
    ws.column_dimensions['E'].width = 15
    ws.column_dimensions['F'].width = 20
    ws.column_dimensions['G'].width = 20
    ws.column_dimensions['H'].width = 20
    ws.column_dimensions['I'].width = 20
    ws.column_dimensions['J'].width = 20
    ws.column_dimensions['K'].width = 20
    ws.column_dimensions['L'].width = 20
    ws.column_dimensions['M'].width = 20
    ws.column_dimensions['N'].width = 20
    ws.column_dimensions['O'].width = 15
    ws.column_dimensions['P'].width = 20
    ws.column_dimensions['Q'].width = 20
    ws.column_dimensions['R'].width = 25
    ws.column_dimensions['S'].width = 30
    ws.column_dimensions['T'].width = 15
    ws.column_dimensions['U'].width = 15
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer

def generate_pdf(df, present_emp_nos, summary_data, report_period, rham_w_a5, rham_m_a5, emp201_data, total_employees, scheduled_employees, non_scheduled_employees, emp_no_order):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=landscape(A4))
    styles = getSampleStyleSheet()
    elements = []

    # Title
    elements.append(Paragraph("MIBFA - Contributions Summary", styles['Heading1']))
    elements.append(Paragraph(report_period, styles['Heading2']))
    elements.append(Paragraph("(This report has been automatically generated without Human intervention)", styles['Italic']))
    elements.append(Spacer(1, 12))

    # Front Page Summary Section
    elements.append(Paragraph("Summary of Totals Payable", styles['Heading3']))
    elements.append(Spacer(1, 6))

    # Employee Counts Table
    emp_counts_data = [
        ['Category', 'Count'],
        ['Total Employees (paid dispute levies)', total_employees],
        ['Scheduled Employees (with pension contribution)', scheduled_employees],
        ['Non-Scheduled Employees', non_scheduled_employees]
    ]
    emp_counts_table = Table(emp_counts_data, colWidths=[600, 200])
    emp_counts_table.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.grey),
        ('TEXTCOLOR', (0,0), (-1,0), colors.whitesmoke),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,-1), 10),
        ('BOTTOMPADDING', (0,0), (-1,0), 12),
        ('BACKGROUND', (0,1), (-1,-1), colors.white),
        ('GRID', (0,0), (-1,-1), 1, colors.black)
    ]))
    elements.append(emp_counts_table)
    elements.append(Spacer(1, 12))

    # Payables Summary Heading
    elements.append(Paragraph("PAYABLES SUMMARY", styles['Heading4']))
    elements.append(Spacer(1, 6))

    # MIBFA Payables Table
    mibfa_data = [
        ['Description', 'Amount'],
        ['METAL AND ENGINEERING INDUSTRIES BARGAINING COUNCIL LEVIES', f"{summary_data['total_barging_dispute']:.2f}"],
        ['METAL AND ENGINEERING INDUSTRIES BARGAINING COUNCIL SICK PAY FUND CONTRIBUTIONS', f"{summary_data['total_sick']:.2f}"],
        ['METAL INDUSTRIES PROVIDENT FUND CONTRIBUTIONS', f"{summary_data['total_pension']:.2f}"],
        ['Total MIBFA Contributions', f"{summary_data['total_all']:.2f}"]
    ]
    mibfa_table = Table(mibfa_data, colWidths=[600, 200])
    mibfa_table.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.grey),
        ('TEXTCOLOR', (0,0), (-1,0), colors.whitesmoke),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTNAME', (0,4), (-1,4), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,-1), 10),
        ('BOTTOMPADDING', (0,0), (-1,0), 12),
        ('BACKGROUND', (0,1), (-1,3), colors.white),
        ('BACKGROUND', (0,4), (-1,4), colors.lightgrey),
        ('GRID', (0,0), (-1,-1), 1, colors.black)
    ]))
    elements.append(mibfa_table)
    elements.append(Spacer(1, 12))

    # GIWUSA Table
    giwusa_data = [
        ['Description', 'Amount'],
        ['GIWUSA Total (Union fees)', f"{emp201_data['total_giwusa']:.2f}"]
    ]
    giwusa_table = Table(giwusa_data, colWidths=[600, 200])
    giwusa_table.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.grey),
        ('TEXTCOLOR', (0,0), (-1,0), colors.whitesmoke),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTNAME', (0,1), (-1,1), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,-1), 10),
        ('BOTTOMPADDING', (0,0), (-1,0), 12),
        ('BACKGROUND', (0,1), (-1,1), colors.white),
        ('GRID', (0,0), (-1,-1), 1, colors.black)
    ]))
    elements.append(giwusa_table)
    elements.append(Spacer(1, 12))

    # EMP201 Table
    emp201_summary_data = [
        ['Description', 'Amount'],
        ['Total PAYE', f"{emp201_data['total_paye']:.2f}"],
        ['Total UIF', f"{emp201_data['total_uif']:.2f}"],
        ['Total SDL', f"{emp201_data['total_sdl']:.2f}"],
        ['Total EMP201', f"{emp201_data['total_emp201']:.2f}"]
    ]
    emp201_table = Table(emp201_summary_data, colWidths=[600, 200])
    emp201_table.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.grey),
        ('TEXTCOLOR', (0,0), (-1,0), colors.whitesmoke),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTNAME', (0,4), (-1,4), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,-1), 10),
        ('BOTTOMPADDING', (0,0), (-1,0), 12),
        ('BACKGROUND', (0,1), (-1,3), colors.white),
        ('BACKGROUND', (0,4), (-1,4), colors.lightgrey),
        ('GRID', (0,0), (-1,-1), 1, colors.black)
    ]))
    elements.append(emp201_table)
    elements.append(Spacer(1, 24))
    elements.append(PageBreak())

    # Employee Contributions Table
    elements.append(Paragraph("Employee Contributions", styles['Heading3']))
    # Format data with rounding
    df_formatted = df.copy()
    numeric_cols = df_formatted.select_dtypes(include=['number']).columns
    for col in numeric_cols:
        if col in ['Shifts', 'Normal hours']:
            df_formatted[col] = df_formatted[col].fillna(0).round(0).astype(int)
        else:
            df_formatted[col] = df_formatted[col].fillna(0).round(2)
    data = [df_formatted.columns.tolist()] + df_formatted.values.tolist()
    # Use Paragraph for headers to enable wrapping
    header_style = styles['Normal']
    header_style.wordWrap = 'CJK'
    headers = [Paragraph(h, header_style) for h in df_formatted.columns]
    data[0] = headers
    table = Table(data, colWidths=[50, 60, 40, 50, 60, 60, 60, 60, 60, 60, 60, 60])
    style = TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.grey),
        ('TEXTCOLOR', (0,0), (-1,0), colors.whitesmoke),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,-1), 8),
        ('BOTTOMPADDING', (0,0), (-1,0), 12),
        ('BACKGROUND', (0,1), (-1,-2), colors.white),
        ('BACKGROUND', (0,-1), (-1,-1), colors.lightgrey),
        ('FONTNAME', (0,-1), (-1,-1), 'Helvetica-Bold'),
        ('GRID', (0,0), (-1,-1), 1, colors.black)
    ])
    table.setStyle(style)
    elements.append(table)
    elements.append(Spacer(1, 12))
    elements.append(PageBreak())

    # Employee Counts
    elements.append(Paragraph("Employee Counts", styles['Heading3']))
    count_data = [
        ['Category', 'Count'],
        ['Total Employees (paid dispute levies)', total_employees],
        ['Scheduled Employees (with pension contribution)', scheduled_employees],
        ['Non-Scheduled Employees', non_scheduled_employees]
    ]
    count_table = Table(count_data, colWidths=[600, 200])
    count_table.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.grey),
        ('TEXTCOLOR', (0,0), (-1,0), colors.whitesmoke),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('BOTTOMPADDING', (0,0), (-1,0), 12),
        ('BACKGROUND', (0,1), (-1,-1), colors.white),
        ('GRID', (0,0), (-1,-1), 1, colors.black)
    ]))
    elements.append(count_table)
    elements.append(Spacer(1, 12))
    elements.append(PageBreak())

    # MIBFA Summary
    elements.append(Paragraph("MIBFA Summary", styles['Heading3']))
    summary_categories = [
        'Dispute - Comp Co.',
        'Dispute - Emp',
        'Admin Levy - Comp Co.',
        'Admin Levy - Emp',
        'METAL AND ENGINEERING INDUSTRIES BARGAINING COUNCIL LEVIES',
        'Sick - Comp Co.',
        'Sick - Emp',
        'METAL AND ENGINEERING INDUSTRIES BARGAINING COUNCIL SICK PAY FUND CONTRIBUTIONS',
        'Pension - Comp Co.',
        'Pension - Emp',
        'METAL INDUSTRIES PROVIDENT FUND CONTRIBUTIONS',
        'Total of MIBFA contributions'
    ]
    summary_amounts = [
        f"{summary_data['barging_comp_co']:.2f}",
        f"{summary_data['barging_emp']:.2f}",
        f"{summary_data['dispute_comp_co']:.2f}",
        f"{summary_data['dispute_emp']:.2f}",
        f"{summary_data['total_barging_dispute']:.2f}",
        f"{summary_data['sick_comp_co']:.2f}",
        f"{summary_data['sick_emp']:.2f}",
        f"{summary_data['total_sick']:.2f}",
        f"{summary_data['pension_comp_co']:.2f}",
        f"{summary_data['pension_emp']:.2f}",
        f"{summary_data['total_pension']:.2f}",
        f"{summary_data['total_all']:.2f}"
    ]

    # Create Paragraphs for categories to allow wrapping
    wrap_style = styles['Normal']
    wrap_style.fontSize = 9
    wrap_style.alignment = 0  # Left align
    category_paragraphs = [Paragraph(cat, wrap_style) for cat in summary_categories]

    # Header row
    header_row = [Paragraph('Category', wrap_style), Paragraph('Amount', wrap_style)]
    header_row[0].fontName = 'Helvetica-Bold'
    header_row[1].fontName = 'Helvetica-Bold'

    # Data rows
    data_rows = []
    for i, (cat_para, amt) in enumerate(zip(category_paragraphs, summary_amounts)):
        row = [cat_para, Paragraph(amt, wrap_style)]
        if i == 4 or i == 7 or i == 10 or i == 11:  # Bold rows for totals
            row[0].fontName = 'Helvetica-Bold'
            row[1].fontName = 'Helvetica-Bold'
        data_rows.append(row)

    summary_data_list = [header_row] + data_rows
    summary_table = Table(summary_data_list, colWidths=[650, 150])
    summary_table.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.grey),
        ('TEXTCOLOR', (0,0), (-1,0), colors.whitesmoke),
        ('ALIGN', (0,0), (-1,-1), 'LEFT'),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,-1), 9),
        ('BOTTOMPADDING', (0,0), (-1,0), 12),
        ('BACKGROUND', (0,1), (-1,11), colors.white),
        ('BACKGROUND', (0,12), (-1,12), colors.lightgrey),
        ('LEFTPADDING', (0,0), (-1,-1), 6),
        ('RIGHTPADDING', (0,0), (-1,-1), 6),
        ('TOPPADDING', (0,0), (-1,-1), 6),
        ('BOTTOMPADDING', (0,1), (-1,-1), 6),
        ('GRID', (0,0), (-1,-1), 1, colors.black)
    ]))
    elements.append(summary_table)
    elements.append(Spacer(1, 12))
    elements.append(PageBreak())

    # Period Check
    elements.append(Paragraph("Period Check", styles['Heading3']))
    match_check = "Match" if str(rham_w_a5)[-10:] == str(rham_m_a5)[-10:] else "No Match"
    period_data = [
        ['Rham W', rham_w_a5],
        ['Rham M', rham_m_a5],
        ['Match Check', match_check]
    ]
    period_table = Table(period_data, colWidths=[600, 200])
    period_table.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.grey),
        ('TEXTCOLOR', (0,0), (-1,0), colors.whitesmoke),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('BOTTOMPADDING', (0,0), (-1,0), 12),
        ('BACKGROUND', (0,1), (-1,-1), colors.white),
        ('FONTSIZE', (0,0), (-1,-1), 10),
        ('GRID', (0,0), (-1,-1), 1, colors.black)
    ]))
    elements.append(period_table)
    elements.append(Spacer(1, 12))
    elements.append(PageBreak())

    # EMP201 Summary
    elements.append(Paragraph("EMP201 Summary", styles['Heading3']))
    emp201_data_list = [
        ['Category', 'Amount'],
        ['PAYE - MTC: Rham W', f"{emp201_data['paye_w']:.2f}"],
        ['PAYE - MTC: Rham M', f"{emp201_data['paye_m']:.2f}"],
        ['Total PAYE', f"{emp201_data['total_paye']:.2f}"],
        ['UIF: Rham W', f"{emp201_data['uif_w']:.2f}"],
        ['UIF: Rham M', f"{emp201_data['uif_m']:.2f}"],
        ['Total UIF', f"{emp201_data['total_uif']:.2f}"],
        ['SDL: Rham W', f"{emp201_data['sdl_w']:.2f}"],
        ['SDL: Rham M', f"{emp201_data['sdl_m']:.2f}"],
        ['Total SDL', f"{emp201_data['total_sdl']:.2f}"],
        ['Total EMP201', f"{emp201_data['total_emp201']:.2f}"]
    ]
    emp201_table = Table(emp201_data_list, colWidths=[600, 200])
    emp201_table.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.grey),
        ('TEXTCOLOR', (0,0), (-1,0), colors.whitesmoke),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('BOTTOMPADDING', (0,0), (-1,0), 12),
        ('BACKGROUND', (0,1), (-1,9), colors.white),
        ('BACKGROUND', (0,10), (-1,10), colors.lightgrey),
        ('FONTNAME', (0,3), (-1,3), 'Helvetica-Bold'),
        ('FONTNAME', (0,6), (-1,6), 'Helvetica-Bold'),
        ('FONTNAME', (0,9), (-1,9), 'Helvetica-Bold'),
        ('FONTNAME', (0,10), (-1,10), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,-1), 10),
        ('GRID', (0,0), (-1,-1), 1, colors.black)
    ]))
    elements.append(emp201_table)
    elements.append(Spacer(1, 12))
    elements.append(PageBreak())

    # GIWUSA Total
    elements.append(Paragraph("GIWUSA Total", styles['Heading3']))
    giwusa_data = [
        ['Description', 'Amount'],
        ['GIWUSA Total (Union fees)', f"{emp201_data['total_giwusa']:.2f}"]
    ]
    giwusa_table = Table(giwusa_data, colWidths=[600, 200])
    giwusa_table.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.grey),
        ('TEXTCOLOR', (0,0), (-1,0), colors.whitesmoke),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTNAME', (0,1), (-1,1), 'Helvetica-Bold'),
        ('BOTTOMPADDING', (0,0), (-1,0), 12),
        ('BACKGROUND', (0,1), (-1,1), colors.white),
        ('FONTSIZE', (0,0), (-1,-1), 10),
        ('GRID', (0,0), (-1,-1), 1, colors.black)
    ]))
    elements.append(giwusa_table)

    doc.build(elements)
    buffer.seek(0)
    return buffer.getvalue()

if rham_w_file and rham_m_file:
    emp_no_order = default_emp_no_order
   
    try:
        # Save uploaded files to temporary files
        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp_w:
            tmp_w.write(rham_w_file.read())
            tmp_w_path = tmp_w.name
        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp_m:
            tmp_m.write(rham_m_file.read())
            tmp_m_path = tmp_m.name
        # Read Rham W and Rham M cell A5 for comparison
        wb_w = openpyxl.load_workbook(tmp_w_path)
        ws_w = wb_w.active
        rham_w_a5 = ws_w['A5'].value if ws_w['A5'].value else f"Rham Equipment (Pty) Ltd (Monthlies)\nConsolidated Transaction Analysis Report\nDivisions: (31/31) - Branches: (7/7) - Directorates: (11/11) - Pay Points: (3/3)\nReport Period: {datetime(2025, 10, 1).strftime('%d-%b-%Y')} to {datetime(2025, 10, 31).strftime('%d-%b-%Y')}"
      
        wb_m = openpyxl.load_workbook(tmp_m_path)
        ws_m = wb_m.active
        rham_m_a5 = ws_m['A5'].value if ws_m['A5'].value else f"Rham Equipment (Pty) Ltd (Monthlies)\nConsolidated Transaction Analysis Report\nDivisions: (31/31) - Branches: (7/7) - Directorates: (11/11) - Pay Points: (3/3)\nReport Period: {datetime(2025, 10, 1).strftime('%d-%b-%Y')} to {datetime(2025, 10, 31).strftime('%d-%b-%Y')}"
        # Compare A5 values
        if rham_w_a5 != rham_m_a5:
            st.error(f"🚫 The reporting periods of the transaction analysis do not match:\n- Rham W: {rham_w_a5}\n- Rham M: {rham_m_a5}")
            raise ValueError("Reporting periods do not match")
        # Extract report period for A2 and summary
        report_period = extract_report_period(rham_w_a5)
        # Parse for dynamic filename
        parts = report_period.split(" to ")
        if len(parts) == 2:
            end_date_str = parts[1].strip()
            try:
                date_obj = datetime.strptime(end_date_str, "%d-%b-%Y")
                month_name = date_obj.strftime("%B")
                year = date_obj.strftime("%Y")
                template_filename = f"5R01807 {month_name} {year}.xlsx"
            except ValueError:
                template_filename = "MIBFA_New_Template.xlsx"
        else:
            template_filename = "MIBFA_New_Template.xlsx"
        # Find ID column names for dtype
        header_row_num = 8 # 1-based row number for header
        header_values_w = [cell.value for cell in ws_w[header_row_num]]
        id_col_name_w = next((hv for hv in header_values_w if hv and "ID Number" in str(hv)), None)
        dtype_dict_w = {id_col_name_w: str} if id_col_name_w else {}
        header_values_m = [cell.value for cell in ws_m[header_row_num]]
        id_col_name_m = next((hv for hv in header_values_m if hv and "ID Number" in str(hv)), None)
        dtype_dict_m = {id_col_name_m: str} if id_col_name_m else {}
        # Read Excel files from temporary files with dtype for ID
        df_w = pd.read_excel(tmp_w_path, header=7, dtype=dtype_dict_w, engine="openpyxl")
        df_m = pd.read_excel(tmp_m_path, header=7, dtype=dtype_dict_m, engine="openpyxl")
        # Clean up temporary files
        os.remove(tmp_w_path)
        os.remove(tmp_m_path)
        # Check for Emp No.
        w_columns = df_w.columns
        m_columns = df_m.columns
        emp_no_w = next((col for col in w_columns if "Emp No" in col), None)
        emp_no_m = next((col for col in m_columns if "Emp No" in col), None)
        if not emp_no_w:
            raise ValueError("Column containing 'Emp No' not found in Rham W Excel file")
        if not emp_no_m:
            raise ValueError("Column containing 'Emp No' not found in Rham M Excel file")
        # Find surname and initials columns
        surname_col = next((col for col in w_columns if "SURNAME" in str(col).upper()), None)
        initials_col = next((col for col in w_columns if "INITIALS" in str(col).upper()), None)
        if surname_col and initials_col:
            pass
        else:
            st.warning("Surname or Initials column not found. Column C in the new template will be empty for member names.")
        # Find employment date column
        employment_date_col = next((col for col in w_columns if "Date of Employment" in col), None)
        if employment_date_col:
            pass
        else:
            st.warning("Date of Employment column not found. Column E in the new template will be empty for engagement dates.")
        # Get columns for EMP201 Summary and GIWUSA
        paye_w_col = next((col for col in w_columns if "PAYE - MTC" in col), None)
        paye_m_col = next((col for col in m_columns if "PAYE - MTC" in col), None)
        uif_w_cols = [col for col in w_columns if "UIF" in col]
        uif_m_cols = [col for col in m_columns if "UIF" in col]
        sdl_w_col = next((col for col in w_columns if "Skills Development Levy" in col), None)
        sdl_m_col = next((col for col in m_columns if "Skills Development Levy" in col), None)
        giwusa_w_col = next((col for col in w_columns if "GIWUSA" in col), None)
        giwusa_m_col = next((col for col in m_columns if "GIWUSA" in col), None)
        # Check for missing columns
        missing_cols = []
        if not paye_w_col:
            missing_cols.append("PAYE - MTC in Rham W")
        if not paye_m_col:
            missing_cols.append("PAYE - MTC in Rham M")
        if len(uif_w_cols) < 2:
            missing_cols.append("Two UIF columns in Rham W")
        if len(uif_m_cols) < 2:
            missing_cols.append("Two UIF columns in Rham M")
        if not sdl_w_col:
            missing_cols.append("Skills Development Levy in Rham W")
        if not sdl_m_col:
            missing_cols.append("Skills Development Levy in Rham M")
        if not giwusa_w_col:
            missing_cols.append("GIWUSA in Rham W")
        if missing_cols:
            st.warning(f"⚠️ Missing columns: {', '.join(missing_cols)}")
        # Calculate EMP201 and GIWUSA values, excluding the last row
        emp201_data = {}
        if paye_w_col:
            emp201_data["paye_w"] = pd.to_numeric(df_w.iloc[:-1][paye_w_col], errors="coerce").sum().round(2)
        else:
            emp201_data["paye_w"] = 0.0
        if paye_m_col:
            emp201_data["paye_m"] = pd.to_numeric(df_m.iloc[:-1][paye_m_col], errors="coerce").sum().round(2)
        else:
            emp201_data["paye_m"] = 0.0
        emp201_data["total_paye"] = emp201_data["paye_w"] + emp201_data["paye_m"]
        if uif_w_cols:
            emp201_data["uif_w"] = sum(pd.to_numeric(df_w.iloc[:-1][col], errors="coerce").sum().round(2) for col in uif_w_cols)
        else:
            emp201_data["uif_w"] = 0.0
        if uif_m_cols:
            emp201_data["uif_m"] = sum(pd.to_numeric(df_m.iloc[:-1][col], errors="coerce").sum().round(2) for col in uif_m_cols)
        else:
            emp201_data["uif_m"] = 0.0
        emp201_data["total_uif"] = emp201_data["uif_w"] + emp201_data["uif_m"]
        if sdl_w_col:
            emp201_data["sdl_w"] = pd.to_numeric(df_w.iloc[:-1][sdl_w_col], errors="coerce").sum().round(2)
        else:
            emp201_data["sdl_w"] = 0.0
        if sdl_m_col:
            emp201_data["sdl_m"] = pd.to_numeric(df_m.iloc[:-1][sdl_m_col], errors="coerce").sum().round(2)
        else:
            emp201_data["sdl_m"] = 0.0
        emp201_data["total_sdl"] = emp201_data["sdl_w"] + emp201_data["sdl_m"]
        emp201_data["total_emp201"] = emp201_data["total_paye"] + emp201_data["total_uif"] + emp201_data["total_sdl"]
        if giwusa_w_col:
            emp201_data["giwusa_w"] = pd.to_numeric(df_w.iloc[:-1][giwusa_w_col], errors="coerce").sum().round(2)
        else:
            emp201_data["giwusa_w"] = 0.0
        if giwusa_m_col:
            emp201_data["giwusa_m"] = pd.to_numeric(df_m.iloc[:-1][giwusa_m_col], errors="coerce").sum().round(2)
        else:
            emp201_data["giwusa_m"] = 0.0
        emp201_data["total_giwusa"] = emp201_data["giwusa_w"] + emp201_data["giwusa_m"]
        # Trim dataframes to exclude total row
        df_w = df_w.iloc[:-1].copy()
        df_m = df_m.iloc[:-1].copy()
        # Get columns for MIBFA
        w_columns = get_columns_in_order(df_w.columns, desired_column_order)
        m_columns = get_columns_in_order(df_m.columns, desired_column_order, column_mapping)
        # Check for missing columns
        missing_w = [desired_column_order[i] for i, col in enumerate(w_columns) if col is None and desired_column_order[i] != "Shifts"]
        missing_m = [desired_column_order[i] for i, col in enumerate(m_columns) if col is None and desired_column_order[i] != "Shifts"]
        if missing_w:
            st.warning(f"⚠️ Missing MIBFA columns in Rham W: {', '.join(missing_w)}")
        if missing_m:
            st.warning(f"⚠️ Missing MIBFA columns in Rham M: {', '.join(missing_m)}")
        # Create DataFrames
        valid_w_cols = [col for col in w_columns if col is not None and col != "Shifts"]
        valid_m_cols = [col for col in m_columns if col is not None and col != "Shifts"]
        if surname_col and initials_col:
            if surname_col not in valid_w_cols:
                valid_w_cols.append(surname_col)
            if initials_col not in valid_w_cols:
                valid_w_cols.append(initials_col)
            # Assume same for M
            if surname_col not in valid_m_cols:
                valid_m_cols.append(surname_col)
            if initials_col not in valid_m_cols:
                valid_m_cols.append(initials_col)
        if employment_date_col:
            if employment_date_col not in valid_w_cols:
                valid_w_cols.append(employment_date_col)
            if employment_date_col not in valid_m_cols:
                valid_m_cols.append(employment_date_col)
        df_w_filtered = df_w[valid_w_cols]
        m_col_map = {m_col: desired_column_order[i] for i, m_col in enumerate(m_columns) if m_col is not None and m_col != "Shifts"}
        df_m_mapped = df_m[valid_m_cols].rename(columns=m_col_map)
        # Rename df_w_filtered to desired names
        w_col_map = {col: desired_column_order[i] for i, col in enumerate(w_columns) if col is not None and col != "Shifts"}
        df_w_filtered = df_w_filtered.rename(columns=w_col_map)
        # Add Shifts column for template preparation
        df_w_filtered["Shifts"] = df_w_filtered.apply(
            lambda row: 0 if pd.to_numeric(row.get("Provident Fund.1", 0), errors="coerce") == 0 else round((pd.to_numeric(row.get("Normal hours", 0), errors="coerce") / 40 * 5), 0),
            axis=1
        )
        df_m_mapped["Shifts"] = df_m_mapped.apply(
            lambda row: 0 if pd.to_numeric(row.get("Provident Fund.1", 0), errors="coerce") == 0 else round((pd.to_numeric(row.get("Normal hours", 0), errors="coerce") / 40 * 5), 0),
            axis=1
        )
        # Rename for template
        rename_map = {
            "MIBFA Dispute Resolution Levies": "Dispute - Comp Co.",
            "MIBFA - Dispute Resolution Levy": "Dispute - Emp",
            "MEIBC Levy": "Admin Levy - Comp Co.",
            "MEIBC Bargaining Levy": "Admin Levy - Emp",
            "Sick Pay Fund": "Sick - Comp Co.",
            "Sick Pay Fund.1": "Sick - Emp",
            "Provident Fund": "Pension - Comp Co.",
            "Provident Fund.1": "Pension - Emp",
            "Normal hours": "Normal hours",
            "Shifts": "Shifts"
        }
        df_w_renamed = df_w_filtered.rename(columns=rename_map)
        df_m_renamed = df_m_mapped.rename(columns=rename_map)
        # Combine DataFrames for main report
        combined_df = pd.concat([df_w_filtered, df_m_mapped], ignore_index=True)
        combined_df = combined_df[combined_df["Emp No."].notna() & (combined_df["Emp No."] != "")]
        # Calculate Shifts column for main report
        combined_df["Shifts"] = combined_df.apply(
            lambda row: 0 if pd.to_numeric(row.get("Provident Fund.1", 0), errors="coerce") == 0 else round((pd.to_numeric(row.get("Normal hours", 0), errors="coerce") / 40 * 5), 0),
            axis=1
        )
        # Reorder columns
        valid_cols = [col for col in desired_column_order if col in combined_df.columns or col == "Shifts"]
        combined_df = combined_df[valid_cols]
        # Add missing employees
        present_emp_nos = set(combined_df["Emp No."].astype(str))
        missing_emp_nos = [emp for emp in emp_no_order if emp not in present_emp_nos]
        missing_rows = pd.DataFrame(index=range(len(missing_emp_nos)), columns=valid_cols)
        missing_rows["Emp No."] = missing_emp_nos
        combined_df = pd.concat([combined_df, missing_rows], ignore_index=True)
        # Sort by custom order
        emp_no_index = {emp: i for i, emp in enumerate(emp_no_order)}
        combined_df["Emp No."] = combined_df["Emp No."].astype(str)
        combined_df["sort_key"] = combined_df["Emp No."].map(lambda x: emp_no_index.get(x, len(emp_no_order)))
        combined_df = combined_df.sort_values("sort_key").drop(columns=["sort_key"]).reset_index(drop=True)
        # Rename headers to match template
        combined_df = combined_df.rename(columns=rename_map)
        valid_cols = [rename_map.get(col, col) for col in valid_cols]
        # Add total row
        total_row = pd.DataFrame(columns=valid_cols, index=[0])
        total_row["Emp No."] = "Total"
        for col in valid_cols:
            if col != "Emp No." and col != "Shifts" and col != "ID Number":
                total_row[col] = pd.to_numeric(combined_df[col], errors="coerce").sum().round(2)
        total_row["Shifts"] = pd.to_numeric(combined_df[combined_df["Emp No."] != "Total"]["Shifts"], errors="coerce").sum().round(2)
        combined_df = pd.concat([combined_df, total_row], ignore_index=True)
        # Calculate summary data
        summary_data = {
            "barging_comp_co": pd.to_numeric(combined_df[combined_df["Emp No."] != "Total"]["Dispute - Comp Co."], errors="coerce").sum().round(2),
            "barging_emp": pd.to_numeric(combined_df[combined_df["Emp No."] != "Total"]["Dispute - Emp"], errors="coerce").sum().round(2),
            "dispute_comp_co": pd.to_numeric(combined_df[combined_df["Emp No."] != "Total"]["Admin Levy - Comp Co."], errors="coerce").sum().round(2),
            "dispute_emp": pd.to_numeric(combined_df[combined_df["Emp No."] != "Total"]["Admin Levy - Emp"], errors="coerce").sum().round(2),
            "sick_comp_co": pd.to_numeric(combined_df[combined_df["Emp No."] != "Total"]["Sick - Comp Co."], errors="coerce").sum().round(2),
            "sick_emp": pd.to_numeric(combined_df[combined_df["Emp No."] != "Total"]["Sick - Emp"], errors="coerce").sum().round(2),
            "pension_comp_co": pd.to_numeric(combined_df[combined_df["Emp No."] != "Total"]["Pension - Comp Co."], errors="coerce").sum().round(2),
            "pension_emp": pd.to_numeric(combined_df[combined_df["Emp No."] != "Total"]["Pension - Emp"], errors="coerce").sum().round(2)
        }
        summary_data["total_barging_dispute"] = (
            summary_data["barging_comp_co"] + summary_data["barging_emp"] +
            summary_data["dispute_comp_co"] + summary_data["dispute_emp"]
        ).round(2)
        summary_data["total_sick"] = (summary_data["sick_comp_co"] + summary_data["sick_emp"]).round(2)
        summary_data["total_pension"] = (summary_data["pension_comp_co"] + summary_data["pension_emp"]).round(2)
        summary_data["total_all"] = (
            summary_data["total_barging_dispute"] +
            summary_data["total_sick"] +
            summary_data["total_pension"]
        ).round(2)
        # Calculate employee counts
        employee_df = combined_df[combined_df["Emp No."] != "Total"]
        total_employees = len(employee_df[(employee_df["Dispute - Comp Co."].fillna(0) > 0) | (employee_df["Dispute - Emp"].fillna(0) > 0)])
        scheduled_employees = len(employee_df[employee_df["Pension - Comp Co."].fillna(0) > 0])
        non_scheduled_employees = total_employees - scheduled_employees

        # Download buttons at the top before employee count
        col_dl1, col_dl2, col_dl3 = st.columns(3)
        with col_dl1:
            # Generate Original Excel
            excel_buffer = apply_excel_styles(combined_df, present_emp_nos, summary_data, report_period, rham_w_a5, rham_m_a5, emp201_data, total_employees, scheduled_employees, non_scheduled_employees, emp_no_order)
            st.download_button(
                label="📥 Excel Summary",
                data=excel_buffer,
                file_name="MIBFA_Contributions_Extract.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        with col_dl2:
            # Generate New Template Excel
            template_buffer = generate_new_template_excel(df_w_renamed, df_m_renamed, report_period, surname_col, initials_col, employment_date_col)
            st.download_button(
                label="📥 M I B F A - Submission - File",
                data=template_buffer,
                file_name=template_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        with col_dl3:
            # Generate PDF using reportlab
            pdf_data = generate_pdf(combined_df, present_emp_nos, summary_data, report_period, rham_w_a5, rham_m_a5, emp201_data, total_employees, scheduled_employees, non_scheduled_employees, emp_no_order)
            st.download_button(
                label="📥 PDF Summary",
                data=pdf_data,
                file_name="MIBFA_Contributions_Extract.pdf",
                mime="application/pdf"
            )

        # Display Employee Counts in a nice box
        st.subheader("Employee Counts")
        col_count1, col_count2, col_count3 = st.columns(3)
        with col_count1:
            st.metric("Total Employees (paid dispute levies)", total_employees)
        with col_count2:
            st.metric("Scheduled Employees (with pension contribution)", scheduled_employees)
        with col_count3:
            st.metric("Non-Scheduled Employees", non_scheduled_employees)
        # Display MIBFA summary with styled dataframe
        st.subheader("MIBFA Summary")
        summary_df = pd.DataFrame([
            {"Category": "Dispute - Comp Co.", "Amount": summary_data["barging_comp_co"]},
            {"Category": "Dispute - Emp", "Amount": summary_data["barging_emp"]},
            {"Category": "Admin Levy - Comp Co.", "Amount": summary_data["dispute_comp_co"]},
            {"Category": "Admin Levy - Emp", "Amount": summary_data["dispute_emp"]},
            {"Category": "METAL AND ENGINEERING INDUSTRIES BARGAINING COUNCIL LEVIES", "Amount": summary_data["total_barging_dispute"]},
            {"Category": "Sick - Comp Co.", "Amount": summary_data["sick_comp_co"]},
            {"Category": "Sick - Emp", "Amount": summary_data["sick_emp"]},
            {"Category": "METAL AND ENGINEERING INDUSTRIES BARGAINING COUNCIL SICK PAY FUND CONTRIBUTIONS", "Amount": summary_data["total_sick"]},
            {"Category": "Pension - Comp Co.", "Amount": summary_data["pension_comp_co"]},
            {"Category": "Pension - Emp", "Amount": summary_data["pension_emp"]},
            {"Category": "METAL INDUSTRIES PROVIDENT FUND CONTRIBUTIONS", "Amount": summary_data["total_pension"]},
            {"Category": "Total of MIBFA contributions", "Amount": summary_data["total_all"]}
        ])
        styled_summary = summary_df.style.format({"Amount": "{:.2f}"}).set_properties(**{
            'border': '1px solid #ddd',
            'text-align': 'left',
            'padding': '8px'
        }).set_table_styles([{
            'selector': 'th',
            'props': [('background-color', '#f2f2f2'), ('font-weight', 'bold')]
        }]).apply(
            lambda row: ['font-weight: bold; background-color: #e0e0e0' if "LEVIES" in row['Category'] or "CONTRIBUTIONS" in row['Category'] or "Total of MIBFA" in row['Category'] else '' for _ in row],
            axis=1
        )
        st.dataframe(styled_summary)
        # Display EMP201 Summary with styled dataframe
        st.subheader("EMP201 Summary")
        emp201_summary_df = pd.DataFrame([
            {"Category": "PAYE - MTC: Rham W", "Amount": emp201_data["paye_w"]},
            {"Category": "PAYE - MTC: Rham M", "Amount": emp201_data["paye_m"]},
            {"Category": "Total PAYE", "Amount": emp201_data["total_paye"]},
            {"Category": "UIF: Rham W", "Amount": emp201_data["uif_w"]},
            {"Category": "UIF: Rham M", "Amount": emp201_data["uif_m"]},
            {"Category": "Total UIF", "Amount": emp201_data["total_uif"]},
            {"Category": "SDL: Rham W", "Amount": emp201_data["sdl_w"]},
            {"Category": "SDL: Rham M", "Amount": emp201_data["sdl_m"]},
            {"Category": "Total SDL", "Amount": emp201_data["total_sdl"]},
            {"Category": "Total EMP201", "Amount": emp201_data["total_emp201"]}
        ])
        styled_emp201_summary = emp201_summary_df.style.format({"Amount": "{:.2f}"}).set_properties(**{
            'border': '1px solid #ddd',
            'text-align': 'left',
            'padding': '8px'
        }).set_table_styles([{
            'selector': 'th',
            'props': [('background-color', '#f2f2f2'), ('font-weight', 'bold')]
        }]).apply(
            lambda x: ['font-weight: bold; background-color: #e0e0e0' if "Total" in x['Category'] else '' for _ in x],
            axis=1
        )
        st.dataframe(styled_emp201_summary)
        # Display GIWUSA Total in metric
        st.subheader("Additional Totals")
        st.metric("GIWUSA Total (Union fees)", f"{emp201_data['total_giwusa']:.2f}")
    except Exception as e:
        if str(e) != "Reporting periods do not match":
            st.error(f"⚠️ An error occurred: {str(e)}")
    finally:
        # Ensure temporary files are deleted even if an error occurs
        if 'tmp_w_path' in locals():
            try:
                os.remove(tmp_w_path)
            except:
                pass
        if 'tmp_m_path' in locals():
            try:
                os.remove(tmp_m_path)
            except:
                pass

# Add a footer
st.markdown("---")
st.markdown("This is a Automation help tool, All figures need to be recasted back to the main database and retested for accuracy")
