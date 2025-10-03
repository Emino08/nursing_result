import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
import random

# Create a new workbook and select the active sheet
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Student Results"

# Define constants
NUM_YEARS = 4
NUM_SEMESTERS = 2
NUM_MODULES_PER_SEM = 15  # Increased from 9 to 15
NUM_MODULES_PER_YEAR = NUM_MODULES_PER_SEM * NUM_SEMESTERS
COMPREHENSIVE_PAPERS = 5
NUM_STUDENTS = 200  # Increased from 8 to 200

# Build headers and credit headers
headers = ["Student ID", "Student Name"]
credit_headers = [None, None]
year_col_spans = {}
sem_col_spans = {}
year_module_cols = {year: [] for year in range(1, NUM_YEARS + 1)}
year_ch = {}
year_qp = {}
year_gpa = {}
year_status = {}  # Status columns for each year
year_cch = {year: None for year in range(2, NUM_YEARS + 1)}
year_cqp = {year: None for year in range(2, NUM_YEARS + 1)}
year_cgpa = {year: None for year in range(2, NUM_YEARS + 1)}
sgpa_col = None
comp_module_cols = []
comp_ch_col = None
comp_qp_col = None
comp_gpa_col = None
comp_status_col = None  # Status column for comprehensive
final_comp_gpa_col = None
diss_col = None
intern_col = None
fgpa_col = None
final_status_col = None  # Final status column

current_col = 3  # Start after ID and name

for year in range(1, NUM_YEARS + 1):
    year_start = current_col
    for sem in range(1, NUM_SEMESTERS + 1):
        sem_start = current_col
        for m in range(1, NUM_MODULES_PER_SEM + 1):
            headers.append(f"Module {m}")
            credit_headers.append(random.randint(2, 4))
            year_module_cols[year].append(current_col)
            current_col += 1
        sem_col_spans[(year, sem)] = (sem_start, current_col - 1)
    # Calculations for the year
    headers.append("Total CHrs")
    credit_headers.append(None)
    year_ch[year] = current_col
    current_col += 1
    headers.append("Total QPts")
    credit_headers.append(None)
    year_qp[year] = current_col
    current_col += 1
    headers.append("GPA")
    credit_headers.append(None)
    year_gpa[year] = current_col
    current_col += 1
    headers.append("Status")
    credit_headers.append(None)
    year_status[year] = current_col
    current_col += 1
    # Add empty space after status
    headers.append("")
    credit_headers.append(None)
    current_col += 1
    if year > 1:
        headers.append("CTotalCHrs")
        credit_headers.append(None)
        year_cch[year] = current_col
        current_col += 1
        headers.append("CTotalQPts")
        credit_headers.append(None)
        year_cqp[year] = current_col
        current_col += 1
        headers.append("CGPA")
        credit_headers.append(None)
        year_cgpa[year] = current_col
        current_col += 1
    if year == NUM_YEARS:
        headers.append("SGPA")
        credit_headers.append(None)
        sgpa_col = current_col
        current_col += 1
    year_col_spans[year] = (year_start, current_col - 2)  # Exclude the last two spaces

# Comprehensive
comp_start = current_col
for p in range(1, COMPREHENSIVE_PAPERS + 1):
    headers.append(f"Paper {p}")
    credit_headers.append(3)
    comp_module_cols.append(current_col)
    current_col += 1
headers.append("Total CHrs")
credit_headers.append(None)
comp_ch_col = current_col
current_col += 1
headers.append("Total QPts")
credit_headers.append(None)
comp_qp_col = current_col
current_col += 1
headers.append("GPA")
credit_headers.append(None)
comp_gpa_col = current_col
current_col += 1
headers.append("Final GPA")
credit_headers.append(None)
final_comp_gpa_col = current_col
current_col += 1
headers.append("Status")
credit_headers.append(None)
comp_status_col = current_col
current_col += 1
# Space after status
headers.append("")
credit_headers.append(None)
current_col += 1
comp_span = (comp_start, current_col - 2)  # Exclude space

# Other
other_start = current_col
headers.append("Dissertation")
credit_headers.append(None)
diss_col = current_col
current_col += 1
headers.append("Internship")
credit_headers.append(None)
intern_col = current_col
current_col += 1
headers.append("FGPA")
credit_headers.append(None)
fgpa_col = current_col
current_col += 1
headers.append("Final Status")
credit_headers.append(None)
final_status_col = current_col
current_col += 1
# Space after final status
headers.append("")
credit_headers.append(None)
current_col += 1
other_span = (other_start, current_col - 2)  # Exclude space

# Set year headers in row 1
row_year = 1
ws.cell(row=row_year, column=1, value="Student ID").alignment = Alignment(horizontal="center", vertical="center")
ws.merge_cells(start_row=row_year, start_column=1, end_row=row_year + 2, end_column=1)
ws.cell(row=row_year, column=2, value="Student Name").alignment = Alignment(horizontal="center", vertical="center")
ws.merge_cells(start_row=row_year, start_column=2, end_row=row_year + 2, end_column=2)
for year, (start, end) in year_col_spans.items():
    ws.cell(row=row_year, column=start, value=f"Year {year}").alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=row_year, start_column=start, end_row=row_year, end_column=end)
ws.cell(row=row_year, column=comp_span[0], value="Comprehensive").alignment = Alignment(horizontal="center", vertical="center")
ws.merge_cells(start_row=row_year, start_column=comp_span[0], end_row=row_year, end_column=comp_span[1])
ws.cell(row=row_year, column=other_span[0], value="Other").alignment = Alignment(horizontal="center", vertical="center")
ws.merge_cells(start_row=row_year, start_column=other_span[0], end_row=row_year, end_column=other_span[1])

# Set semester sub-headers in row 2
row_sub = 2
for (year, sem), (start, end) in sem_col_spans.items():
    ws.cell(row=row_sub, column=start, value=f"Semester {sem}").alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=row_sub, start_column=start, end_row=row_sub, end_column=end)

# Row 3: Column names
row_headers = 3
for col_idx, header in enumerate(headers, 1):
    if col_idx <= 2:  # Skip the first two columns as they're already merged
        continue
    cell = ws.cell(row=row_headers, column=col_idx, value=header)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

# Row 4: Credit hours
row_credits = 4
for col_idx, credit in enumerate(credit_headers, 1):
    if credit is not None:
        cell = ws.cell(row=row_credits, column=col_idx, value=credit)
        cell.font = Font(italic=True)
        cell.alignment = Alignment(horizontal="center")
        cell.fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
        cell.border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

# Helper function for grade to value
def grade_to_value_formula(cell):
    return f'IF(UPPER({cell})="A",5,IF(UPPER({cell})="B",4,IF(UPPER({cell})="C",3,IF(UPPER({cell})="D",2,IF(UPPER({cell})="E",1,IF(UPPER({cell})="F",0,IF(UPPER({cell})="I",0,0)))))))'

# Create template students with empty grades (ready for data entry)
# First few students will have sample data for testing formulas
students = []
grade_options = ['A', 'B', 'C', 'D', 'E', 'F']

for i in range(1, NUM_STUDENTS + 1):
    if i <= 3:  # Add sample data for first 3 students
        students.append({
            "id": f"ST{i:03d}",  # ST001, ST002, etc.
            "name": f"Student {i:03d}",  # Student 001, Student 002, etc.
            "y1": [random.choice(grade_options) for _ in range(NUM_MODULES_PER_YEAR)],
            "y2": [random.choice(grade_options) for _ in range(NUM_MODULES_PER_YEAR)],
            "y3": [random.choice(grade_options) for _ in range(NUM_MODULES_PER_YEAR)],
            "y4": [random.choice(grade_options) for _ in range(NUM_MODULES_PER_YEAR)],
            "comp": [random.choice(grade_options) for _ in range(COMPREHENSIVE_PAPERS)],
            "diss": random.choice(grade_options),
            "intern": random.choice(grade_options)
        })
    else:  # Empty grades for remaining students
        students.append({
            "id": f"ST{i:03d}",  # ST001, ST002, etc.
            "name": f"Student {i:03d}",  # Student 001, Student 002, etc.
            "y1": [''] * NUM_MODULES_PER_YEAR,  # Empty grades for year 1
            "y2": [''] * NUM_MODULES_PER_YEAR,  # Empty grades for year 2
            "y3": [''] * NUM_MODULES_PER_YEAR,  # Empty grades for year 3
            "y4": [''] * NUM_MODULES_PER_YEAR,  # Empty grades for year 4
            "comp": [''] * COMPREHENSIVE_PAPERS,  # Empty comprehensive grades
            "diss": '',  # Empty dissertation grade
            "intern": ''  # Empty internship grade
        })

# Populate student data starting from row 5
start_student_row = 5
for row_idx, student in enumerate(students, start_student_row):
    # Alternate row colors
    row_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid") if (row_idx % 2 == 0) else None

    # Set student ID and name
    cell = ws.cell(row=row_idx, column=1, value=student["id"])
    cell.alignment = Alignment(horizontal="center")
    if row_fill:
        cell.fill = row_fill
    
    cell = ws.cell(row=row_idx, column=2, value=student["name"])
    cell.alignment = Alignment(horizontal="left")
    if row_fill:
        cell.fill = row_fill

    # Function to set grades
    def set_grades(cols, grades):
        for col, grade in zip(cols, grades):
            cell = ws.cell(row=row_idx, column=col, value=grade.upper() if grade else '')
            cell.alignment = Alignment(horizontal="center")
            cell.border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
            if row_fill:
                cell.fill = row_fill

    # Set grades for each year
    for year in range(1, NUM_YEARS + 1):
        set_grades(year_module_cols[year], student[f"y{year}"])

    # Set comprehensive grades
    set_grades(comp_module_cols, student["comp"])

    # Set dissertation and internship
    ws.cell(row=row_idx, column=diss_col, value=student["diss"].upper()).alignment = Alignment(horizontal="center")
    ws.cell(row=row_idx, column=intern_col, value=student["intern"].upper()).alignment = Alignment(horizontal="center")

    # Apply formulas for each year
    for year in range(1, NUM_YEARS + 1):
        ch_cell = get_column_letter(year_ch[year]) + str(row_idx)
        qp_cell = get_column_letter(year_qp[year]) + str(row_idx)
        gpa_cell = get_column_letter(year_gpa[year]) + str(row_idx)

        ch_formula = '+'.join([f'{get_column_letter(c)}{row_credits}' for c in year_module_cols[year]])
        qp_formula = '+'.join([f'{get_column_letter(c)}{row_credits}*{grade_to_value_formula(get_column_letter(c) + str(row_idx))}' for c in year_module_cols[year]])

        ws.cell(row=row_idx, column=year_ch[year], value=f'={ch_formula}')
        ws.cell(row=row_idx, column=year_qp[year], value=f'={qp_formula}')
        ws.cell(row=row_idx, column=year_gpa[year], value=f'=IF({ch_cell}=0,0,{qp_cell}/{ch_cell})')
        
        # Status formula for each year
        status_cell = get_column_letter(year_status[year]) + str(row_idx)
        ws.cell(row=row_idx, column=year_status[year], value=f'=IF({gpa_cell}>=2.0,"PASS","FAIL")')

        if year > 1:
            if year == 2:
                prev_ch_cell = get_column_letter(year_ch[1]) + str(row_idx)
                prev_qp_cell = get_column_letter(year_qp[1]) + str(row_idx)
            else:
                prev_ch_cell = get_column_letter(year_cch[year - 1]) + str(row_idx)
                prev_qp_cell = get_column_letter(year_cqp[year - 1]) + str(row_idx)

            cch_cell = get_column_letter(year_cch[year]) + str(row_idx)
            cqp_cell = get_column_letter(year_cqp[year]) + str(row_idx)
            cgpa_cell = get_column_letter(year_cgpa[year]) + str(row_idx)

            ws.cell(row=row_idx, column=year_cch[year], value=f'={prev_ch_cell}+{ch_cell}')
            ws.cell(row=row_idx, column=year_cqp[year], value=f'={prev_qp_cell}+{qp_cell}')
            ws.cell(row=row_idx, column=year_cgpa[year], value=f'=IF({cch_cell}=0,0,{cqp_cell}/{cch_cell})')

    # SGPA
    if sgpa_col:
        ws.cell(row=row_idx, column=sgpa_col, value=f'={get_column_letter(year_cgpa[NUM_YEARS]) + str(row_idx)}*0.6')

    # Comprehensive formulas
    comp_ch_cell = get_column_letter(comp_ch_col) + str(row_idx)
    comp_qp_cell = get_column_letter(comp_qp_col) + str(row_idx)
    comp_gpa_cell = get_column_letter(comp_gpa_col) + str(row_idx)

    comp_ch_formula = '+'.join([f'{get_column_letter(c)}{row_credits}' for c in comp_module_cols])
    comp_qp_formula = '+'.join([f'{get_column_letter(c)}{row_credits}*{grade_to_value_formula(get_column_letter(c) + str(row_idx))}' for c in comp_module_cols])

    ws.cell(row=row_idx, column=comp_ch_col, value=f'={comp_ch_formula}')
    ws.cell(row=row_idx, column=comp_qp_col, value=f'={comp_qp_formula}')
    ws.cell(row=row_idx, column=comp_gpa_col, value=f'=IF({comp_ch_cell}=0,0,{comp_qp_cell}/{comp_ch_cell})')
    ws.cell(row=row_idx, column=final_comp_gpa_col, value=f'={comp_gpa_cell}*0.3')
    
    # Comprehensive status formula
    ws.cell(row=row_idx, column=comp_status_col, value=f'=IF({comp_gpa_cell}>=2.0,"PASS","FAIL")')

    # FGPA
    diss_score = f'({grade_to_value_formula(get_column_letter(diss_col) + str(row_idx))}/5)*0.1'
    intern_score = f'({grade_to_value_formula(get_column_letter(intern_col) + str(row_idx))}/5)*0.1'
    fgpa_cell = get_column_letter(fgpa_col) + str(row_idx)
    ws.cell(row=row_idx, column=fgpa_col, value=f'={get_column_letter(sgpa_col) + str(row_idx)}+{get_column_letter(final_comp_gpa_col) + str(row_idx)}+{diss_score}+{intern_score}')
    
    # Final status formula
    ws.cell(row=row_idx, column=final_status_col, value=f'=IF(AND({fgpa_cell}>=2.0,{get_column_letter(comp_status_col) + str(row_idx)}="PASS"),"GRADUATE","FAIL")')

    # Apply styles to all cells in the row
    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=row_idx, column=col)
        cell.border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        if row_fill and col > 1:
            cell.fill = row_fill
        if col in list(year_gpa.values()) + list(year_cgpa.values()) + [sgpa_col, comp_gpa_col, final_comp_gpa_col, fgpa_col]:
            cell.number_format = '0.00'
            cell.alignment = Alignment(horizontal="center")
        elif col in list(year_ch.values()) + list(year_qp.values()) + list(year_cch.values()) + list(year_cqp.values()) + [comp_ch_col, comp_qp_col]:
            cell.number_format = '0'
            cell.alignment = Alignment(horizontal="center")
        elif col in list(year_status.values()) + [comp_status_col, final_status_col]:
            cell.alignment = Alignment(horizontal="center")
            # Color formatting for status
            if col in list(year_status.values()) + [comp_status_col, final_status_col]:
                cell.font = Font(bold=True)

# Add conditional formatting for status columns
green_fill = PatternFill(start_color="00FF00", end_color="00FF00", fill_type="solid")
red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")

# Apply conditional formatting to all status columns
status_columns = list(year_status.values()) + [comp_status_col, final_status_col]
for status_col in status_columns:
    if status_col:
        status_range = f"{get_column_letter(status_col)}{start_student_row}:{get_column_letter(status_col)}{start_student_row + NUM_STUDENTS - 1}"
        
        # PASS = Green background
        pass_rule = CellIsRule(operator='equal', formula=['"PASS"'], fill=green_fill, font=Font(color="FFFFFF", bold=True))
        ws.conditional_formatting.add(status_range, pass_rule)
        
        # FAIL = Red background
        fail_rule = CellIsRule(operator='equal', formula=['"FAIL"'], fill=red_fill, font=Font(color="FFFFFF", bold=True))
        ws.conditional_formatting.add(status_range, fail_rule)
        
        # GRADUATE = Green background
        if status_col == final_status_col:
            graduate_rule = CellIsRule(operator='equal', formula=['"GRADUATE"'], fill=green_fill, font=Font(color="FFFFFF", bold=True))
            ws.conditional_formatting.add(status_range, graduate_rule)

# Adjust column widths
for col in range(1, len(headers) + 1):
    letter = get_column_letter(col)
    if headers[col - 1] == "":
        ws.column_dimensions[letter].width = 2
    elif col == 1:  # Student ID
        ws.column_dimensions[letter].width = 10
    elif col == 2:  # Student Name
        ws.column_dimensions[letter].width = 20
    else:
        ws.column_dimensions[letter].width = 12

# Freeze panes
ws.freeze_panes = ws.cell(row=start_student_row, column=3)

# Add notes section
notes_start_row = start_student_row + NUM_STUDENTS + 2
notes = [
    "CALCULATION NOTES:",
    "",
    "Grade Values: A=5, B=4, C=3, D=2, E=1, F=0, I=0 (case-insensitive)",
    "",
    "Academic Calculations:",
    "• Total CHrs = Sum of credit hours for modules/papers",
    "• Total QPts = Sum of (credit hour × grade value) for each module/paper",
    "• GPA = Total QPts ÷ Total CHrs",
    "• CTotalCHrs = Previous cumulative CHrs + Current year CHrs",
    "• CTotalQPts = Previous cumulative QPts + Current year QPts",
    "• CGPA = CTotalQPts ÷ CTotalCHrs",
    "",
    "Final Calculations:",
    "• SGPA = Final CGPA × 0.6 (60% weight)",
    "• Final Comp GPA = Comprehensive GPA × 0.3 (30% weight)",
    "• Dissertation Score = (Grade Value ÷ 5) × 0.1 (10% weight)",
    "• Internship Score = (Grade Value ÷ 5) × 0.1 (10% weight)",
    "• FGPA = SGPA + Final Comp GPA + Dissertation Score + Internship Score",
    "",
    "Status Determination:",
    "• Year/Comprehensive Status: PASS if GPA ≥ 2.0, otherwise FAIL",
    "• Final Status: GRADUATE if FGPA ≥ 2.0 AND Comprehensive Status = PASS",
    "",
    "Color Coding:",
    "• Green = PASS/GRADUATE",
    "• Red = FAIL",
    "",
    "All formulas are automatically calculated when grades are entered."
]

# Create notes with proper formatting
for i, note in enumerate(notes):
    cell = ws.cell(row=notes_start_row + i, column=1, value=note)
    if note.startswith("CALCULATION NOTES:"):
        cell.font = Font(bold=True, size=14)
    elif note.startswith(("Academic", "Final", "Status", "Color")):
        cell.font = Font(bold=True, italic=True)
    elif note.startswith("•"):
        cell.font = Font(italic=True)
    else:
        cell.font = Font(italic=True)

# Save the workbook
wb.save("Student_Results_Updated.xlsx")
print("Excel file 'Student_Results_Updated.xlsx' created successfully.")

# Note: To add a button for inserting new rows with formulas:
# 1. Open the file in Excel.
# 2. Enable Developer tab (File > Options > Customize Ribbon > Check Developer).
# 3. Go to Developer > Insert > Button (Form Control).
# 4. Draw the button somewhere (e.g., next to the table).
# 5. Assign macro: Right-click the button > Assign Macro > New.
# 6. In the VBA editor, paste the following code:

# Sub AddNewRow()
#     Dim ws As Worksheet
#     Set ws = ThisWorkbook.Sheets("Student Results")
#     Dim lastRow As Long
#     lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
#     ws.Rows(lastRow + 1).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove
#     ws.Rows(lastRow).Copy
#     ws.Rows(lastRow + 1).PasteSpecial Paste:=xlPasteFormulas
#     ws.Rows(lastRow + 1).PasteSpecial Paste:=xlPasteFormats
#     Application.CutCopyMode = False
# End Sub

# 7. Save the file.
# Now, clicking the button will add a new row with copied formulas.

# For adding more modules: Insert columns within a semester's module range, add module name and credit hour, then update the Total CHrs and Total QPts formulas for that year to include the new column's term in the sum.