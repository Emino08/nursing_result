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
year_name_cols = {}
year_id_cols = {}
year_cumulative_cols = {}  # For cumulative columns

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
    
    # Add cumulative columns immediately after status for Year 2 Semester 4 and Year 3 Semester 6
    # (excluding PRE-NURSING from cumulative calculations)
    if year in ['Year 2 Semester 4', 'Year 3 Semester 6']:
        headers.extend([f"{year} Cum CHrs", f"{year} Cum QPts", f"{year} Cum GPA"])
        credit_headers.extend([None, None, None])
        
        year_cumulative_cols[year] = {
            'cum_ch_col': current_col,
            'cum_qp_col': current_col + 1,
            'cum_gpa_col': current_col + 2
        }
        current_col += 3
    
    # Add empty space column before Name and ID columns
    headers.append("")  # Empty column for spacing
    credit_headers.append(None)
    current_col += 1
    
    # Add Name column after status
    headers.append(f"{year} Name")
    credit_headers.append(None)
    year_name_cols[year] = current_col
    current_col += 1
    
    # Add ID column after Name
    headers.append(f"{year} ID")
    credit_headers.append(None)
    year_id_cols[year] = current_col
    current_col += 1
    
    # Store year information
    # End column is before: Status (1) + Cumulative (3 if exists) + Empty (1) + Name (1) + ID (1)
    if year in year_cumulative_cols:
        # For years with cumulative: exclude Status, Cum CHrs, Cum QPts, Cum GPA, Empty, Name, ID
        year_modules[year] = {
            'start_col': year_start_col,
            'end_col': current_col - 7  # 7 = Status(1) + Cumulative(3) + Empty(1) + Name(1) + ID(1)
        }
    else:
        # For years without cumulative: exclude Status, Empty, Name, ID
        year_modules[year] = {
            'start_col': year_start_col,
            'end_col': current_col - 4  # 4 = Status(1) + Empty(1) + Name(1) + ID(1)
        }

# Set headers
for col, (header, credit) in enumerate(zip(headers, credit_headers), 1):
    cell = ws.cell(row=1, column=col, value=header)
    cell.alignment = center_align
    cell.font = white_font if col > 2 else black_font  # First two columns (names) use black font
    cell.fill = header_fill if col > 2 else PatternFill()  # First two columns have no fill
    cell.border = border
    
    if credit is not None:
        credit_cell = ws.cell(row=2, column=col, value=credit)
        credit_cell.alignment = center_align
        credit_cell.fill = subheader_fill
        credit_cell.border = border

# Helper function for grade to value (for manual calculation reference)
def grade_to_value(grade):
    if not isinstance(grade, str):
        return 0
    grade = grade.upper()
    return {
        'A': 5, 'B': 4, 'C': 3, 'D': 2, 'E': 1, 'F': 0, 'I': 0
    }.get(grade, 0)

# Helper function to create grade value formula
def grade_to_value_formula(cell_ref):
    return f'IF(UPPER({cell_ref})="A",5,IF(UPPER({cell_ref})="B",4,IF(UPPER({cell_ref})="C",3,IF(UPPER({cell_ref})="D",2,IF(UPPER({cell_ref})="E",1,IF(OR(UPPER({cell_ref})="F",UPPER({cell_ref})="I"),0,0))))))'

# Create dummy students with full names
dummy_students = [
    {
        'full_name': 'Johnson, Mary Elizabeth',
        'performance': ['A', 'A', 'B', 'A', 'B']  # High performer
    },
    {
        'full_name': 'Smith, Robert James',
        'performance': ['B', 'C', 'B', 'C', 'B']  # Average performer
    },
    {
        'full_name': 'Williams, Sarah Ann',
        'performance': ['C', 'D', 'C', 'C', 'D']  # Borderline performer
    },
    {
        'full_name': 'Brown, Michael David',
        'performance': ['D', 'F', 'D', 'F', 'D']  # Failing student
    },
    {
        'full_name': 'Davis, Jennifer Lynn',
        'performance': ['A', 'C', 'B', 'D', 'A']  # Mixed performance
    }
]

# Function to split full name into last and first names
def split_name(full_name):
    if ', ' in full_name:
        last_name, first_name = full_name.split(', ', 1)
        return last_name.strip(), first_name.strip()
    else:
        parts = full_name.split()
        if len(parts) >= 2:
            return parts[-1], ' '.join(parts[:-1])
        else:
            return full_name, ''

# Function to generate ID from initials
def generate_id_from_name(last_name, first_name, student_number):
    """Generate ID using initials if no ID number is provided"""
    if not last_name or not first_name:
        return f"STU{student_number:03d}"
    
    # Get first letter of last name and first letter of first name
    last_initial = last_name[0].upper() if last_name else 'S'
    first_initial = first_name[0].upper() if first_name else 'T'
    
    # Create ID: LastInitialFirstInitial + student number
    return f"{last_initial}{first_initial}{student_number:03d}"

# Populate student data with formulas
for student_idx in range(NUM_STUDENTS):
    row = student_idx + 3  # Start from row 3 (after headers and credits)
    
    if student_idx < len(dummy_students):
        student = dummy_students[student_idx]
        full_name = student['full_name']
        performance = student['performance']
    else:
        full_name = f"Student, {student_idx+1:03d}"  # Format: "Student, 006" for easy sorting
        performance = None  # No performance data - grades will be empty
    
    # Split and set names
    last_name, first_name = split_name(full_name)
    ws.cell(row=row, column=1, value=last_name).alignment = center_align
    ws.cell(row=row, column=2, value=first_name).alignment = center_align
    
    # For each year, populate grades and create formulas
    for year_idx, year in enumerate(years):
        year_data = df[df['Year'] == year]
        year_info = year_modules[year]
        total_cols = year_total_cols[year]
        
        # Get module columns for this year
        module_cols = list(range(year_info['start_col'], year_info['start_col'] + len(year_data)))
        
        # Populate grades for modules
        for mod_idx, (_, module) in enumerate(year_data.iterrows()):
            col = year_info['start_col'] + mod_idx
            
            # Only populate grades for the first 5 sample students
            if student_idx < len(dummy_students):
                perf_idx = (student_idx + year_idx + mod_idx) % len(performance)
                grade = performance[perf_idx]
                
                # Set the grade for sample students
                grade_cell = ws.cell(row=row, column=col, value=grade)
                grade_cell.alignment = center_align
            else:
                # Leave grade columns empty for other students (to be filled manually)
                grade_cell = ws.cell(row=row, column=col, value="")
                grade_cell.alignment = center_align
        
        # Create formulas for totals
        ch_col_letter = get_column_letter(total_cols['ch_col'])
        qp_col_letter = get_column_letter(total_cols['qp_col'])
        gpa_col_letter = get_column_letter(total_cols['gpa_col'])
        status_col_letter = get_column_letter(year_status_cols[year])
        
        # Total Credit Hours formula (sum of credit hours from row 2)
        ch_formula_parts = []
        for col in module_cols:
            ch_formula_parts.append(f'{get_column_letter(col)}$2')
        ch_formula = f'=SUM({",".join(ch_formula_parts)})'
        
        # Total Quality Points formula (sum of credit_hour * grade_value)
        qp_formula_parts = []
        for col in module_cols:
            grade_cell_ref = f'{get_column_letter(col)}{row}'
            credit_cell_ref = f'{get_column_letter(col)}$2'
            qp_formula_parts.append(f'{credit_cell_ref}*{grade_to_value_formula(grade_cell_ref)}')
        qp_formula = f'=SUM({",".join(qp_formula_parts)})'
        
        # GPA formula (truncated to 1 decimal place, no rounding)
        gpa_formula = f'=IF({ch_col_letter}{row}=0,0,INT(({qp_col_letter}{row}/{ch_col_letter}{row})*10)/10)'
        
        # Status formula
        status_formula = f'=IF({gpa_col_letter}{row}>={PASSING_GPA},"PASS","FAIL")'
        
        # Set the formulas
        ws.cell(row=row, column=total_cols['ch_col'], value=ch_formula).alignment = center_align
        ws.cell(row=row, column=total_cols['qp_col'], value=qp_formula).alignment = center_align
        ws.cell(row=row, column=total_cols['gpa_col'], value=gpa_formula).alignment = center_align
        
        # Set status with conditional formatting
        status_cell = ws.cell(row=row, column=year_status_cols[year], value=status_formula)
        status_cell.alignment = center_align
        
        # Set Name column (full name)
        full_name_for_year = f"{last_name}, {first_name}"
        name_cell = ws.cell(row=row, column=year_name_cols[year], value=full_name_for_year)
        name_cell.alignment = center_align
        
        # Set ID column (generated from initials if no ID provided)
        student_id = generate_id_from_name(last_name, first_name, student_idx + 1)
        id_cell = ws.cell(row=row, column=year_id_cols[year], value=student_id)
        id_cell.alignment = center_align
        
        # Add cumulative formulas for specific years (excluding PRE-NURSING)
        if year in year_cumulative_cols:
            cum_cols = year_cumulative_cols[year]
            cum_ch_col_letter = get_column_letter(cum_cols['cum_ch_col'])
            cum_qp_col_letter = get_column_letter(cum_cols['cum_qp_col'])
            cum_gpa_col_letter = get_column_letter(cum_cols['cum_gpa_col'])
            
            # Determine which years to include in cumulative (exclude PRE-NURSING)
            years_to_include = []
            for y in years:
                if y == 'PRE-NURSING':
                    continue  # Skip PRE-NURSING
                years_to_include.append(y)
                if y == year:
                    break  # Stop at current year
            
            # Build cumulative formulas
            cum_ch_parts = []
            cum_qp_parts = []
            
            for y in years_to_include:
                if y in year_total_cols:
                    y_ch_col = get_column_letter(year_total_cols[y]['ch_col'])
                    y_qp_col = get_column_letter(year_total_cols[y]['qp_col'])
                    cum_ch_parts.append(f'{y_ch_col}{row}')
                    cum_qp_parts.append(f'{y_qp_col}{row}')
            
            # Cumulative Credit Hours formula
            cum_ch_formula = f'=SUM({",".join(cum_ch_parts)})' if cum_ch_parts else '=0'
            
            # Cumulative Quality Points formula
            cum_qp_formula = f'=SUM({",".join(cum_qp_parts)})' if cum_qp_parts else '=0'
            
            # Cumulative GPA formula (truncated to 1 decimal place, no rounding)
            cum_gpa_formula = f'=IF({cum_ch_col_letter}{row}=0,0,INT(({cum_qp_col_letter}{row}/{cum_ch_col_letter}{row})*10)/10)'
            
            # Set cumulative formulas
            ws.cell(row=row, column=cum_cols['cum_ch_col'], value=cum_ch_formula).alignment = center_align
            ws.cell(row=row, column=cum_cols['cum_qp_col'], value=cum_qp_formula).alignment = center_align
            ws.cell(row=row, column=cum_cols['cum_gpa_col'], value=cum_gpa_formula).alignment = center_align

# Apply conditional formatting to status cells
for row in range(3, NUM_STUDENTS + 3):
    for year in years:
        status_col = year_status_cols[year]
        status_cell = ws.cell(row=row, column=status_col)
        
        # We'll use a simple approach - check the GPA value and apply formatting
        gpa_col = year_total_cols[year]['gpa_col']
        gpa_cell_ref = f'{get_column_letter(gpa_col)}{row}'
        
        # Add conditional formatting formula that changes color based on status
        status_cell.value = f'=IF({gpa_cell_ref}>={PASSING_GPA},"PASS","FAIL")'

# Adjust column widths
for col in range(1, len(headers) + 1):
    col_letter = get_column_letter(col)
    header = headers[col - 1] if col <= len(headers) else ""
    
    if header == "":  # Empty spacing columns
        ws.column_dimensions[col_letter].width = 3
    elif col <= 2:  # First and Last Name columns
        ws.column_dimensions[col_letter].width = 18
    elif "Name" in str(header):  # Year-specific Name columns
        ws.column_dimensions[col_letter].width = 20
    elif "ID" in str(header):  # ID columns
        ws.column_dimensions[col_letter].width = 10
    else:
        ws.column_dimensions[col_letter].width = 12

# Freeze panes at the first data row and after name columns
ws.freeze_panes = ws.cell(row=3, column=3)

# Add conditional formatting rules for pass/fail status
from openpyxl.formatting.rule import FormulaRule

# Rule for PASS (green background)
pass_rule = FormulaRule(
    formula=[f'INDIRECT(ADDRESS(ROW(),COLUMN()-1))>={PASSING_GPA}'],
    fill=pass_fill
)

# Rule for FAIL (red background)
fail_rule = FormulaRule(
    formula=[f'INDIRECT(ADDRESS(ROW(),COLUMN()-1))<{PASSING_GPA}'],
    fill=fail_fill
)

# Apply conditional formatting to all status columns
for year in years:
    status_col = year_status_cols[year]
    col_letter = get_column_letter(status_col)
    status_range = f'{col_letter}3:{col_letter}{NUM_STUDENTS + 2}'
    
    ws.conditional_formatting.add(status_range, pass_rule)
    ws.conditional_formatting.add(status_range, fail_rule)

# Add notes section
notes_row = NUM_STUDENTS + 5
notes = [
    "NOTES:",
    "1. Grades: A=5, B=4, C=3, D=2, E=1, F=0, I=0 (case-insensitive)",
    f"2. Passing GPA threshold: {PASSING_GPA}",
    "3. Total CHrs = Sum of credit hours for modules (automatic formula)",
    "4. Total QPts = Sum of (credit hour × grade value) for each module (automatic formula)",
    "5. GPA = Total QPts / Total CHrs (automatic formula, truncated to 1 decimal place, no rounding)",
    f"6. Status: PASS if GPA ≥ {PASSING_GPA}, FAIL if GPA < {PASSING_GPA} (automatic formula)",
    "7. Names are split into Last Name and First Name columns",
    "8. Empty columns provide spacing between year sections",
    "9. ID columns use initials + student number (e.g., JM001 for Johnson, Mary)",
    "10. Cumulative columns (Cum CHrs, Cum QPts, Cum GPA) exclude PRE-NURSING grades",
    "11. Cumulative calculations appear after Year 2 Semester 4 and Year 3 Semester 6",
    "12. All calculations update automatically when grades are changed"
]

for i, note in enumerate(notes):
    ws.cell(row=notes_row + i, column=1, value=note)

# Save the workbook
wb.save("Nursing_Results_Final.xlsx")
print("Enhanced nursing results spreadsheet 'Nursing_Results_Final.xlsx' has been created successfully!")
print("Features included:")
print("- Automatic formulas for all calculations")
print("- Last Name and First Name columns")
print("- ID columns with initial-based IDs")
print("- GPA truncated to 1 decimal place (no rounding up)")
print("- Cumulative columns (excluding PRE-NURSING)")
print("- Empty spacing columns after status sections")
print("- Conditional formatting for pass/fail status")
print("- All formulas update automatically when grades change")