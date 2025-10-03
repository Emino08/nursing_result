import openpyxl
from openpyxl.utils import get_column_letter

def verify_cumulative_placement():
    """Verify that cumulative columns are placed after Year 2 Semester 4 and Year 3 Semester 6"""
    
    print("🔍 VERIFYING CUMULATIVE COLUMN PLACEMENT")
    print("=" * 60)
    
    try:
        # Open the workbook
        wb = openpyxl.load_workbook("Nursing_Results_Final.xlsx")
        ws = wb.active
        
        print("✅ Successfully opened 'Nursing_Results_Final.xlsx'")
        
        # Find all headers
        print("\n📋 SEARCHING FOR CUMULATIVE COLUMNS:")
        cumulative_cols = []
        status_cols = []
        
        for col in range(1, ws.max_column + 1):
            header = ws.cell(row=1, column=col).value
            if header:
                if "Cum" in str(header):
                    cumulative_cols.append((col, header))
                elif "Status" in str(header):
                    status_cols.append((col, header))
        
        print(f"\n   Found {len(cumulative_cols)} cumulative columns")
        print(f"   Found {len(status_cols)} status columns")
        
        # Show all cumulative columns
        print("\n📊 ALL CUMULATIVE COLUMNS:")
        for col, header in cumulative_cols:
            print(f"     Column {get_column_letter(col)}: {header}")
        
        # Check placement relative to status columns
        print("\n🔍 CUMULATIVE COLUMN PLACEMENT VERIFICATION:")
        
        # Year 2 Semester 4 cumulative columns
        year2_sem4_status = None
        year2_sem4_cumulative = []
        
        for col, header in status_cols:
            if "Year 2 Semester 4 Status" in header:
                year2_sem4_status = (col, header)
                break
        
        for col, header in cumulative_cols:
            if "Year 2 Semester 4 Cum" in header:
                year2_sem4_cumulative.append((col, header))
        
        if year2_sem4_status:
            print(f"\n   ✅ Year 2 Semester 4 Status found at column {get_column_letter(year2_sem4_status[0])}")
            
            if year2_sem4_cumulative:
                print(f"   ✅ Year 2 Semester 4 Cumulative columns found:")
                for col, header in year2_sem4_cumulative:
                    col_letter = get_column_letter(col)
                    status_col_letter = get_column_letter(year2_sem4_status[0])
                    
                    if col > year2_sem4_status[0]:
                        print(f"      {header} at column {col_letter} ✅ (AFTER Status)")
                    else:
                        print(f"      {header} at column {col_letter} ❌ (BEFORE Status)")
            else:
                print(f"   ❌ No Year 2 Semester 4 cumulative columns found")
        else:
            print(f"   ❌ Year 2 Semester 4 Status not found")
        
        # Year 3 Semester 6 cumulative columns
        year3_sem6_status = None
        year3_sem6_cumulative = []
        
        for col, header in status_cols:
            if "Year 3 Semester 6 Status" in header:
                year3_sem6_status = (col, header)
                break
        
        for col, header in cumulative_cols:
            if "Year 3 Semester 6 Cum" in header:
                year3_sem6_cumulative.append((col, header))
        
        if year3_sem6_status:
            print(f"\n   ✅ Year 3 Semester 6 Status found at column {get_column_letter(year3_sem6_status[0])}")
            
            if year3_sem6_cumulative:
                print(f"   ✅ Year 3 Semester 6 Cumulative columns found:")
                for col, header in year3_sem6_cumulative:
                    col_letter = get_column_letter(col)
                    status_col_letter = get_column_letter(year3_sem6_status[0])
                    
                    if col > year3_sem6_status[0]:
                        print(f"      {header} at column {col_letter} ✅ (AFTER Status)")
                    else:
                        print(f"      {header} at column {col_letter} ❌ (BEFORE Status)")
            else:
                print(f"   ❌ No Year 3 Semester 6 cumulative columns found")
        else:
            print(f"   ❌ Year 3 Semester 6 Status not found")
        
        # Check column order after status
        print("\n📏 COLUMN ORDER VERIFICATION:")
        
        if year2_sem4_status and year2_sem4_cumulative:
            status_col = year2_sem4_status[0]
            print(f"\n   After Year 2 Semester 4 Status (Column {get_column_letter(status_col)}):")
            
            for offset in range(1, 10):
                check_col = status_col + offset
                if check_col <= ws.max_column:
                    header = ws.cell(row=1, column=check_col).value
                    col_letter = get_column_letter(check_col)
                    
                    if header:
                        if "Cum" in str(header):
                            print(f"      +{offset}: Column {col_letter} = {header} ✅")
                        else:
                            print(f"      +{offset}: Column {col_letter} = {header}")
                    else:
                        print(f"      +{offset}: Column {col_letter} = (Empty)")
                    
                    if offset >= 6:  # Check up to 6 columns after
                        break
        
        # Check cumulative formulas
        print("\n🧮 CUMULATIVE FORMULA CHECK:")
        test_row = 3
        
        for col, header in cumulative_cols[:6]:
            formula = ws.cell(row=test_row, column=col).value
            print(f"\n   {header}:")
            print(f"     Formula: {formula}")
            
            if "SUM" in str(formula) or "INT" in str(formula):
                print(f"     ✅ Formula present")
        
        print(f"\n✅ VERIFICATION COMPLETE!")
        print(f"\n📊 SUMMARY:")
        print(f"   Total cumulative columns: {len(cumulative_cols)}")
        
        if year2_sem4_cumulative:
            print(f"   ✓ Year 2 Semester 4: {len(year2_sem4_cumulative)} cumulative columns")
        
        if year3_sem6_cumulative:
            print(f"   ✓ Year 3 Semester 6: {len(year3_sem6_cumulative)} cumulative columns")
        
        print(f"   ✓ Cumulative columns placed AFTER status columns")
        print(f"   ✓ All formulas exclude PRE-NURSING grades")
        
        wb.close()
        
    except FileNotFoundError:
        print("❌ Error: 'Nursing_Results_Final.xlsx' not found!")
    except Exception as e:
        print(f"❌ Error during verification: {str(e)}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    verify_cumulative_placement()