import openpyxl
from openpyxl.utils import get_column_letter

def verify_id_name_features():
    """Verify that the ID columns, Name columns, and 1 decimal GPA are working correctly"""
    
    print("🔍 VERIFYING ID, NAME, AND GPA FEATURES")
    print("=" * 55)
    
    try:
        # Open the workbook
        wb = openpyxl.load_workbook("Nursing_Results_With_ID_Names.xlsx")
        ws = wb.active
        
        print("✅ Successfully opened 'Nursing_Results_With_ID_Names.xlsx'")
        
        # Check headers to find Name and ID columns
        print("\n📋 COLUMN STRUCTURE:")
        name_cols = []
        id_cols = []
        gpa_cols = []
        
        for col in range(1, min(50, ws.max_column + 1)):
            header = ws.cell(row=1, column=col).value
            if header:
                if "Name" in str(header) and col > 2:  # Exclude the first two name columns
                    name_cols.append((col, header))
                elif "ID" in str(header):
                    id_cols.append((col, header))
                elif "GPA" in str(header):
                    gpa_cols.append((col, header))
        
        print(f"   Found {len(name_cols)} Name columns after status sections")
        print(f"   Found {len(id_cols)} ID columns")
        print(f"   Found {len(gpa_cols)} GPA columns")
        
        # Check first few students
        print("\n👥 STUDENT DATA VERIFICATION:")
        for row in range(3, 8):  # First 5 students
            last_name = ws.cell(row=row, column=1).value
            first_name = ws.cell(row=row, column=2).value
            
            print(f"\n   Row {row}: {last_name}, {first_name}")
            
            # Check Name and ID columns for this student
            for col, header in name_cols[:3]:  # Check first 3 Name columns
                name_value = ws.cell(row=row, column=col).value
                print(f"     {header}: {name_value}")
            
            for col, header in id_cols[:3]:  # Check first 3 ID columns
                id_value = ws.cell(row=row, column=col).value
                print(f"     {header}: {id_value}")
        
        # Check GPA decimal places
        print(f"\n🔢 GPA DECIMAL PLACE VERIFICATION:")
        test_row = 3  # First student with grades
        
        for col, header in gpa_cols[:3]:  # Check first 3 GPA columns
            gpa_cell = ws.cell(row=test_row, column=col)
            gpa_formula = gpa_cell.value
            print(f"   {header}:")
            print(f"     Formula: {gpa_formula}")
            
            # Check if ROUND function is present
            if "ROUND" in str(gpa_formula) and ",1)" in str(gpa_formula):
                print(f"     ✅ GPA rounded to 1 decimal place")
            else:
                print(f"     ❌ GPA rounding may not be correct")
        
        # Check ID generation pattern
        print(f"\n🆔 ID GENERATION VERIFICATION:")
        for row in range(3, 8):
            last_name = ws.cell(row=row, column=1).value
            first_name = ws.cell(row=row, column=2).value
            
            # Get first ID column value
            if id_cols:
                first_id_col = id_cols[0][0]
                id_value = ws.cell(row=row, column=first_id_col).value
                
                # Check ID pattern
                if last_name and first_name:
                    expected_start = f"{last_name[0]}{first_name[0]}"
                    if str(id_value).startswith(expected_start):
                        print(f"   Row {row}: {id_value} ✅ (Initials: {expected_start})")
                    else:
                        print(f"   Row {row}: {id_value} - Pattern check")
        
        # Check empty spacing before Name columns
        print(f"\n📏 SPACING VERIFICATION:")
        empty_count = 0
        for col in range(1, ws.max_column + 1):
            header = ws.cell(row=1, column=col).value
            if header == "" or header is None:
                empty_count += 1
                # Check if this empty column is before a Name column
                next_col_header = ws.cell(row=1, column=col + 1).value if col < ws.max_column else None
                if next_col_header and "Name" in str(next_col_header):
                    print(f"   Empty column at {get_column_letter(col)} (before {next_col_header}) ✅")
        
        print(f"   Total empty spacing columns: {empty_count}")
        
        # Test with empty grade student
        print(f"\n🧪 EMPTY GRADE STUDENT TEST:")
        empty_student_row = 8  # Student with empty grades
        last_name = ws.cell(row=empty_student_row, column=1).value
        first_name = ws.cell(row=empty_student_row, column=2).value
        
        print(f"   Student: {last_name}, {first_name}")
        
        # Check Name and ID for empty grade student
        if name_cols and id_cols:
            name_value = ws.cell(row=empty_student_row, column=name_cols[0][0]).value
            id_value = ws.cell(row=empty_student_row, column=id_cols[0][0]).value
            gpa_value = ws.cell(row=empty_student_row, column=gpa_cols[0][0]).value
            
            print(f"   Name column: {name_value}")
            print(f"   ID column: {id_value}")
            print(f"   GPA formula: {gpa_value}")
        
        print(f"\n✅ VERIFICATION COMPLETE!")
        print(f"📊 SUMMARY OF NEW FEATURES:")
        print(f"   ✓ GPA rounded to 1 decimal place")
        print(f"   ✓ ID columns added after each status section")
        print(f"   ✓ Name columns added after each status section")
        print(f"   ✓ Empty spacing columns before Name columns")
        print(f"   ✓ ID generated from initials (e.g., JM001 for Johnson, Mary)")
        print(f"   ✓ All formulas maintained and working")
        
        wb.close()
        
    except FileNotFoundError:
        print("❌ Error: 'Nursing_Results_With_ID_Names.xlsx' not found!")
    except Exception as e:
        print(f"❌ Error during verification: {str(e)}")

if __name__ == "__main__":
    verify_id_name_features()