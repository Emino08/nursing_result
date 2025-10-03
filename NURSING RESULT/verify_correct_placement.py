import openpyxl

# Load the workbook
wb = openpyxl.load_workbook('Nursing_Results_Final.xlsx')
ws = wb.active

print("=" * 70)
print("VERIFICATION: Cumulative Column Placement After Status")
print("=" * 70)

# Get all headers
headers = []
for col in range(1, ws.max_column + 1):
    cell_value = ws.cell(row=1, column=col).value
    if cell_value:
        headers.append((col, str(cell_value)))

# Find Year 2 Semester 4 Status
y2s4_status_col = None
for col, header in headers:
    if 'Year 2 Semester 4 Status' in header:
        y2s4_status_col = col
        break

# Find Year 3 Semester 6 Status
y3s6_status_col = None
for col, header in headers:
    if 'Year 3 Semester 6 Status' in header:
        y3s6_status_col = col
        break

print(f"\n📍 YEAR 2 SEMESTER 4:")
print(f"   Status Column: {openpyxl.utils.get_column_letter(y2s4_status_col)} (column {y2s4_status_col})")
print(f"\n   Columns immediately after Status:")
for i in range(1, 7):
    next_col = y2s4_status_col + i
    header = ws.cell(row=1, column=next_col).value
    col_letter = openpyxl.utils.get_column_letter(next_col)
    print(f"      {col_letter} ({next_col}): {header}")
    if i == 3:
        print(f"      ^^^ These should be Cum CHrs, Cum QPts, Cum GPA ^^^")
        break

print(f"\n📍 YEAR 3 SEMESTER 6:")
print(f"   Status Column: {openpyxl.utils.get_column_letter(y3s6_status_col)} (column {y3s6_status_col})")
print(f"\n   Columns immediately after Status:")
for i in range(1, 7):
    next_col = y3s6_status_col + i
    header = ws.cell(row=1, column=next_col).value
    col_letter = openpyxl.utils.get_column_letter(next_col)
    print(f"      {col_letter} ({next_col}): {header}")
    if i == 3:
        print(f"      ^^^ These should be Cum CHrs, Cum QPts, Cum GPA ^^^")
        break

# Verify the exact column order
print("\n" + "=" * 70)
print("✅ EXPECTED COLUMN ORDER:")
print("=" * 70)
print("   Status → Cum CHrs → Cum QPts → Cum GPA → Empty → Name → ID")

print("\n" + "=" * 70)
print("🔍 ACTUAL COLUMN ORDER (Year 2 Semester 4):")
print("=" * 70)
for i in range(0, 7):
    col_num = y2s4_status_col + i
    header = ws.cell(row=1, column=col_num).value or "(empty)"
    col_letter = openpyxl.utils.get_column_letter(col_num)
    print(f"   {col_letter}: {header}")

print("\n" + "=" * 70)
print("🔍 ACTUAL COLUMN ORDER (Year 3 Semester 6):")
print("=" * 70)
for i in range(0, 7):
    col_num = y3s6_status_col + i
    header = ws.cell(row=1, column=col_num).value or "(empty)"
    col_letter = openpyxl.utils.get_column_letter(col_num)
    print(f"   {col_letter}: {header}")

# Check if placement is correct
y2_correct = (
    'Cum CHrs' in str(ws.cell(row=1, column=y2s4_status_col + 1).value) and
    'Cum QPts' in str(ws.cell(row=1, column=y2s4_status_col + 2).value) and
    'Cum GPA' in str(ws.cell(row=1, column=y2s4_status_col + 3).value)
)

y3_correct = (
    'Cum CHrs' in str(ws.cell(row=1, column=y3s6_status_col + 1).value) and
    'Cum QPts' in str(ws.cell(row=1, column=y3s6_status_col + 2).value) and
    'Cum GPA' in str(ws.cell(row=1, column=y3s6_status_col + 3).value)
)

print("\n" + "=" * 70)
print("📊 VERIFICATION RESULT:")
print("=" * 70)
if y2_correct and y3_correct:
    print("   ✅ SUCCESS! Cumulative columns are IMMEDIATELY after Status columns!")
    print("   ✅ Year 2 Semester 4: Status → Cum CHrs → Cum QPts → Cum GPA")
    print("   ✅ Year 3 Semester 6: Status → Cum CHrs → Cum QPts → Cum GPA")
else:
    print("   ❌ ERROR: Cumulative columns are NOT in the correct position!")
    if not y2_correct:
        print("   ❌ Year 2 Semester 4 placement is incorrect")
    if not y3_correct:
        print("   ❌ Year 3 Semester 6 placement is incorrect")

print("=" * 70)
