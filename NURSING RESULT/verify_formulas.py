import openpyxl

def verify_formulas():
    """Verify that the Excel file has all the expected formulas."""
    
    wb = openpyxl.load_workbook("Student_Results_Updated.xlsx")
    ws = wb.active
    
    print("Verifying Excel file formulas...")
    print("=" * 50)
    
    # Check first student (row 5) for sample formulas
    student_row = 5
    
    # Check year 1 calculations (example columns)
    print(f"Row {student_row} (First Student) Formula Verification:")
    print("-" * 40)
    
    # Find key columns by checking headers
    headers = []
    for col in range(1, ws.max_column + 1):
        header_cell = ws.cell(row=3, column=col)
        headers.append(header_cell.value)
    
    # Look for calculation columns
    for col_idx, header in enumerate(headers, 1):
        if header and ("CHrs" in str(header) or "QPts" in str(header) or "GPA" in str(header) or "Status" in str(header)):
            cell = ws.cell(row=student_row, column=col_idx)
            if cell.value and str(cell.value).startswith('='):
                print(f"Column {col_idx} ({header}): {cell.value}")
    
    print("\nStatus Column Conditional Formatting:")
    print("-" * 40)
    
    # Check conditional formatting rules
    for rule_range, rules in ws.conditional_formatting._cf_rules.items():
        if any("Status" in str(header) for header in headers if header):
            print(f"Range {rule_range}: {len(rules)} conditional formatting rules applied")
    
    print("\nSample Data Verification:")
    print("-" * 40)
    
    # Check first few students have data
    for row in range(5, 8):  # First 3 students
        student_name = ws.cell(row=row, column=2).value  # Column 2 is name
        print(f"Row {row}: {student_name}")
        
        # Check if they have some grades
        grades_found = 0
        for col in range(3, min(ws.max_column, 20)):  # Check first few grade columns
            cell_value = ws.cell(row=row, column=col).value
            if cell_value and cell_value != '' and not str(cell_value).startswith('='):
                grades_found += 1
        
        print(f"  Found {grades_found} grade entries")
    
    print("\nStructure Verification:")
    print("-" * 40)
    print(f"Total columns: {ws.max_column}")
    print(f"Total rows: {ws.max_row}")
    print(f"Headers found: {len([h for h in headers if h and h != ''])}")
    print(f"Empty space columns: {len([h for h in headers if h == ''])}")
    
    # Check for Student ID and Name columns
    if headers[0] == "Student ID" and headers[1] == "Student Name":
        print("✓ Student ID and Name columns correctly positioned")
    else:
        print("✗ Student ID and Name columns not found in expected positions")
    
    # Look for status columns
    status_cols = [i for i, h in enumerate(headers) if h and "Status" in str(h)]
    print(f"✓ Found {len(status_cols)} status columns at positions: {status_cols}")
    
    wb.close()
    print("\nVerification complete!")

if __name__ == "__main__":
    verify_formulas()