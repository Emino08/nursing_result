import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
import pandas as pd
import random

# Read the nursing curriculum
df = pd.read_csv('nursing_curriculum.csv')

# Create a new workbook and select the active sheet
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Nursing Results"

# Constants
NUM_STUDENTS = 200
PASSING_GPA = 3.0  # Passing mark threshold

# Style configurations
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
subheader_fill = PatternFill(start_color="8EA9DB", end_color="8EA9DB", fill_type="solid")
pass_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
fail_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
white_font = Font(color="FFFFFF", bold=True)
black_font = Font(color="000000", bold=True)
center_align = Alignment(horizontal="center", vertical="center")
border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# Process curriculum data
years = df['Year'].unique()
headers = ['Last Name', 'First Name']  # Changed to separate name columns
credit_headers = [None, None]  # None for name columns
current_col = 3  # Start from column 3 now

# Dictionary to store column indices
year_modules = {}
year_total_cols = {}
year_status_cols = {}

# Process each year and its modules
for year in years:
    year_data = df[df['Year'] == year]
    year_start_col = current_col
    
    # Add module columns
    for _, row in year_data.iterrows():
        headers.append(f"{row['Code']}\n{row['Module']}")
        credit_headers.append(float(row.iloc[-1]) if pd.notna(row.iloc[-1]) else None)
        current_col += 1
    
    # Add year total columns
    headers.extend([f"{year} Total CHrs", f"{year} Total QPts", f"{year} GPA"])
    credit_headers.extend([None, None, None])
    
    year_total_cols[year] = {
        'ch_col': current_col,
        'qp_col': current_col + 1,
        'gpa_col': current_col + 2
    }
    
    # Add status column for this year
    headers.append(f"{year} Status")
    credit_headers.append(None)
    year_status_cols[year] = current_col + 3
    
    current_col += 4
    
    # Store year information
    year_modules[year] = {
        'start_col': year_start_col,
        'end_col': current_col - 1
    }

# Set headers
for col, (header, credit) in enumerate(zip(headers, credit_headers), 1):
    cell = ws.cell(row=1, column=col, value=header)
    cell.alignment = center_align
    cell.font = white_font if col > 1 else black_font
    cell.fill = header_fill if col > 1 else PatternFill()
    cell.border = border
    
    if credit is not None:
        credit_cell = ws.cell(row=2, column=col, value=credit)
        credit_cell.alignment = center_align
        credit_cell.fill = subheader_fill
        credit_cell.border = border

# Helper function for grade to value
def grade_to_value(grade):
    if not isinstance(grade, str):
        return 0
    grade = grade.upper()
    return {
        'A': 5, 'B': 4, 'C': 3, 'D': 2, 'E': 1, 'F': 0, 'I': 0
    }.get(grade, 0)

# Create 5 dummy students with different performance levels
dummy_students = [
    {
        'name': 'Student 001',
        'performance': ['A', 'A', 'B', 'A', 'B']  # High performer
    },
    {
        'name': 'Student 002',
        'performance': ['B', 'C', 'B', 'C', 'B']  # Average performer
    },
    {
        'name': 'Student 003',
        'performance': ['C', 'D', 'C', 'C', 'D']  # Borderline performer
    },
    {
        'name': 'Student 004',
        'performance': ['D', 'F', 'D', 'F', 'D']  # Failing student
    },
    {
        'name': 'Student 005',
        'performance': ['A', 'C', 'B', 'D', 'A']  # Mixed performance
    }
]

# Populate dummy student data
for student_idx, student in enumerate(dummy_students, 1):
    row = student_idx + 2  # Start from row 3 (after headers)
    
    # Set student name
    ws.cell(row=row, column=1, value=student['name']).alignment = center_align
    
    # Initialize cumulative values
    cumulative_ch = 0
    cumulative_qp = 0
    last_year_gpa = None
    
    # For each year
    for year_idx, year in enumerate(years):
        year_data = df[df['Year'] == year]
        year_info = year_modules[year]
        total_cols = year_total_cols[year]
        
        # Skip this year if previous year was failed (except PRE-NURSING)
        if last_year_gpa is not None and last_year_gpa < PASSING_GPA and year != 'PRE-NURSING':
            for col in range(year_info['start_col'], year_info['end_col'] + 1):
                ws.cell(row=row, column=col, value="N/A").alignment = center_align
            continue
        
        # Calculate total credit hours for this year
        year_ch = 0
        year_qp = 0
        
        # For each module in the year
        for mod_idx, (_, module) in enumerate(year_data.iterrows()):
            col = year_info['start_col'] + mod_idx
            
            # Generate a grade based on the student's performance pattern
            perf_idx = (student_idx + year_idx + mod_idx) % len(student['performance'])
            grade = student['performance'][perf_idx]
            
            # Set the grade
            grade_cell = ws.cell(row=row, column=col, value=grade)
            grade_cell.alignment = center_align
            
            # Calculate credit hours and quality points
            credit = float(module.iloc[-1]) if pd.notna(module.iloc[-1]) else 0
            grade_value = grade_to_value(grade)
            
            year_ch += credit
            year_qp += credit * grade_value
        
        # Calculate and set year totals
        ws.cell(row=row, column=total_cols['ch_col'], value=year_ch).alignment = center_align
        ws.cell(row=row, column=total_cols['qp_col'], value=year_qp).alignment = center_align
        
        # Calculate GPA
        gpa = year_qp / year_ch if year_ch > 0 else 0
        gpa_cell = ws.cell(row=row, column=total_cols['gpa_col'], value=round(gpa, 2))
        gpa_cell.alignment = center_align
        
        # Set status
        status = "PASS" if gpa >= PASSING_GPA else "FAIL"
        status_cell = ws.cell(row=row, column=year_status_cols[year], value=status)
        status_cell.alignment = center_align
        status_cell.fill = pass_fill if status == "PASS" else fail_fill
        
        # Update cumulative values
        if year != 'PRE-NURSING':  # Don't include PRE-NURSING in cumulative calculations
            cumulative_ch += year_ch
            cumulative_qp += year_qp
        
        # Store this year's GPA for next iteration
        last_year_gpa = gpa

# Add remaining empty rows for future students
for row in range(len(dummy_students) + 3, NUM_STUDENTS + 3):
    ws.cell(row=row, column=1, value=f"Student {row-2:03d}").alignment = center_align

# Adjust column widths
for col in range(1, len(headers) + 1):
    ws.column_dimensions[get_column_letter(col)].width = 15

# Freeze panes
ws.freeze_panes = ws.cell(row=3, column=2)

# Add notes section
notes = [
    "NOTES:",
    "1. Grades: A=5, B=4, C=3, D=2, E=1, F=0, I=0 (case-insensitive)",
    "2. Passing GPA threshold: 3.0",
    "3. Total CHrs = Sum of credit hours for modules",
    "4. Total QPts = Sum of (credit hour × grade value) for each module",
    "5. GPA = Total QPts / Total CHrs",
    "6. Status: PASS if GPA ≥ 3.0, FAIL if GPA < 3.0"
]

notes_row = NUM_STUDENTS + 5
for i, note in enumerate(notes):
    ws.cell(row=notes_row + i, column=1, value=note)

# Save the workbook
wb.save("Nursing_Results.xlsx")
print("Nursing results spreadsheet has been created successfully!")


    if year != 'PRE-NURSING':
        headers.extend(["CTotalCHrs", "CTotalQPts", "CGPA"])
        credit_headers.extend([None] * 3)
        col_info['year_cch'][year] = current_col
        col_info['year_cqp'][year] = current_col + 1
        col_info['year_cgpa'][year] = current_col + 2
        current_col += 3

    # Space column
    headers.append("")
    credit_headers.append(None)
    current_col += 1
    col_info['year_spans'][year] = (year_start, current_col - 2)

# Helper function for grade to value
def grade_to_value_formula(cell):
    return f'IF(UPPER({cell})="A",5,IF(UPPER({cell})="B",4,IF(UPPER({cell})="C",3,IF(UPPER({cell})="D",2,IF(UPPER({cell})="E",1,IF(UPPER({cell})="F",0,IF(UPPER({cell})="I",0,0)))))))'

# Create dummy data for 5 students with varying grades
dummy_students = [
    {
        'name': 'Student 001',
        'grades': ['A', 'B', 'A', 'B', 'A', 'B', 'A'] * 10  # High performer
    },
    {
        'name': 'Student 002',
        'grades': ['B', 'C', 'B', 'C', 'B', 'C', 'B'] * 10  # Average performer
    },
    {
        'name': 'Student 003',
        'grades': ['C', 'D', 'C', 'D', 'C', 'D', 'C'] * 10  # Borderline
    },
    {
        'name': 'Student 004',
        'grades': ['D', 'F', 'D', 'F', 'D', 'F', 'D'] * 10  # Failing
    },
    {
        'name': 'Student 005',
        'grades': ['A', 'A', 'B', 'B', 'C', 'C', 'D'] * 10  # Mixed performance
    }
]

# Set headers and credit hours
row_year = 1
row_sem = 2
row_headers = 3
row_credits = 4
start_student_row = 5

# Write headers
ws.cell(row=row_year, column=1, value="Student Name").alignment = Alignment(horizontal="center", vertical="center")
ws.merge_cells(start_row=row_year, start_column=1, end_row=row_headers, end_column=1)

# Set year headers
for year, (start, end) in col_info['year_spans'].items():
    ws.cell(row=row_year, column=start, value=year).alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=row_year, start_column=start, end_row=row_year, end_column=end)

# Write column headers
for col_idx, header in enumerate(headers, 1):
    if col_idx == 1:  # Skip student name column
        continue
    cell = ws.cell(row=row_headers, column=col_idx, value=header)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

# Write credit hours
for col_idx, credit in enumerate(credit_headers, 1):
    if credit is not None:
        cell = ws.cell(row=row_credits, column=col_idx, value=credit)
        cell.font = Font(italic=True)
        cell.alignment = Alignment(horizontal="center")
        cell.fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
        cell.border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

# Populate student data
for row_idx, student in enumerate(dummy_students + [{'name': f'Student {i:03d}', 'grades': ['']*len(headers)} for i in range(6, NUM_STUDENTS + 1)], start_student_row):
    # Alternate row colors
    row_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid") if (row_idx % 2 == 0) else None
    
    # Set student name
    cell = ws.cell(row=row_idx, column=1, value=student['name'])
    cell.alignment = Alignment(horizontal="left")
    if row_fill:
        cell.fill = row_fill

    # Set grades and formulas
    current_grade_idx = 0
    for year in ['PRE-NURSING', 'Year 1', 'Year 2', 'Year 3']:
        # Set grades for modules
        for col in col_info['year_module_cols'][year]:
            grade = student['grades'][current_grade_idx] if current_grade_idx < len(student['grades']) else ''
            cell = ws.cell(row=row_idx, column=col, value=grade)
            cell.alignment = Alignment(horizontal="center")
            if row_fill:
                cell.fill = row_fill
            current_grade_idx += 1

        # Calculate Total CHrs, QPts, GPA
        ch_cell = get_column_letter(col_info['year_ch'][year]) + str(row_idx)
        qp_cell = get_column_letter(col_info['year_qp'][year]) + str(row_idx)
        gpa_cell = get_column_letter(col_info['year_gpa'][year]) + str(row_idx)
        status_cell = get_column_letter(col_info['year_status'][year]) + str(row_idx)

        ch_formula = '+'.join([f'{get_column_letter(c)}{row_credits}' for c in col_info['year_module_cols'][year]])
        qp_formula = '+'.join([f'{get_column_letter(c)}{row_credits}*{grade_to_value_formula(get_column_letter(c) + str(row_idx))}' for c in col_info['year_module_cols'][year]])
        
        ws.cell(row=row_idx, column=col_info['year_ch'][year], value=f'={ch_formula}')
        ws.cell(row=row_idx, column=col_info['year_qp'][year], value=f'={qp_formula}')
        ws.cell(row=row_idx, column=col_info['year_gpa'][year], value=f'=IF({ch_cell}=0,0,{qp_cell}/{ch_cell})')
        
        # Set status based on GPA
        ws.cell(row=row_idx, column=col_info['year_status'][year], 
                value=f'=IF({gpa_cell}>={PASS_MARK},"PASS","FAIL")')

        # Calculate cumulative values for regular years
        if year != 'PRE-NURSING' and year in col_info['year_cgpa']:
            if year == 'Year 1':
                prev_ch_cell = get_column_letter(col_info['year_ch']['PRE-NURSING']) + str(row_idx)
                prev_qp_cell = get_column_letter(col_info['year_qp']['PRE-NURSING']) + str(row_idx)
            else:
                prev_year = f'Year {int(year.split()[1]) - 1}'
                prev_ch_cell = get_column_letter(col_info['year_cch'][prev_year]) + str(row_idx)
                prev_qp_cell = get_column_letter(col_info['year_cqp'][prev_year]) + str(row_idx)

            cch_cell = get_column_letter(col_info['year_cch'][year]) + str(row_idx)
            cqp_cell = get_column_letter(col_info['year_cqp'][year]) + str(row_idx)
            cgpa_cell = get_column_letter(col_info['year_cgpa'][year]) + str(row_idx)

            ws.cell(row=row_idx, column=col_info['year_cch'][year], value=f'={prev_ch_cell}+{ch_cell}')
            ws.cell(row=row_idx, column=col_info['year_cqp'][year], value=f'={prev_qp_cell}+{qp_cell}')
            ws.cell(row=row_idx, column=col_info['year_cgpa'][year], value=f'=IF({cch_cell}=0,0,{cqp_cell}/{cch_cell})')

# Adjust column widths
for col in range(1, len(headers) + 1):
    letter = get_column_letter(col)
    if headers[col - 1] == "":
        ws.column_dimensions[letter].width = 2
    else:
        ws.column_dimensions[letter].width = max(15, min(40, len(str(headers[col - 1])) + 2))

# Freeze panes
ws.freeze_panes = ws.cell(row=start_student_row, column=2)

# Add notes section
notes_start_row = start_student_row + NUM_STUDENTS + 1
notes = [
    "NOTES:",
    "1. Grades: A=5, B=4, C=3, D=2, E=1, F=0, I=0 (case-insensitive)",
    "2. Total CHrs = Sum of credit hours for modules",
    "3. Total QPts = Sum of (credit hour * grade value) for each module",
    "4. GPA = Total QPts / Total CHrs",
    f"5. Pass/Fail Status: GPA >= {PASS_MARK} = PASS, GPA < {PASS_MARK} = FAIL",
    "6. CTotalCHrs = Previous cumulative CHrs + Current year CHrs",
    "7. CTotalQPts = Previous cumulative QPts + Current year QPts",
    "8. CGPA = CTotalQPts / CTotalCHrs"
]

for i, note in enumerate(notes):
    ws.cell(row=notes_start_row + i, column=1, value=note).font = Font(italic=True)

# Save the workbook
wb.save("Nursing_Results.xlsx")
print("Excel file 'Nursing_Results.xlsx' created successfully.")