import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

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
headers = ['Student Name']
credit_headers = [None]
current_col = 2

# Dictionary to store column indices for each year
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
    
    # Add a spacing column except for the last year
    if year != years[-1]:
        headers.append("")
        credit_headers.append(None)
        current_col += 1
    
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
    ws.column_dimensions[get_column_letter(col)].width = 20

# Freeze panes
ws.freeze_panes = ws.cell(row=3, column=2)

# Add notes section
notes = [
    "NOTES:",
    "1. Grades: A=5, B=4, C=3, D=2, E=1, F=0, I=0 (case-insensitive)",
    f"2. Passing GPA threshold: {PASSING_GPA}",
    "3. Total CHrs = Sum of credit hours for modules",
    "4. Total QPts = Sum of (credit hour × grade value) for each module",
    "5. GPA = Total QPts / Total CHrs",
    f"6. Status: PASS if GPA ≥ {PASSING_GPA}, FAIL if GPA < {PASSING_GPA}",
    "7. Students must PASS Pre-Nursing to proceed to Year 1",
    "8. Students must PASS each year to proceed to the next year"
]

notes_row = NUM_STUDENTS + 5
for i, note in enumerate(notes):
    note_cell = ws.cell(row=notes_row + i, column=1, value=note)
    if i == 0:  # Make the "NOTES:" header bold
        note_cell.font = Font(bold=True)

# Save the workbook
wb.save("Nursing_Results_New.xlsx")
print("Nursing results spreadsheet has been created successfully!")