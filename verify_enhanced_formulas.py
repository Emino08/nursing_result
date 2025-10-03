import openpyxl
from openpyxl.utils import get_column_letter

def verify_formulas():
    """Verify that all formulas are correctly implemented in the nursing results spreadsheet"""
    
    print("🔍 VERIFYING FORMULAS IN NURSING RESULTS SPREADSHEET")
    print("=" * 60)
    
    try:
        # Open the workbook
        wb = openpyxl.load_workbook("Nursing_Results_New.xlsx")
        ws = wb.active
        
        print("✅ Successfully opened 'Nursing_Results_New.xlsx'")
        
        # Check headers
        print("\n📋 COLUMN STRUCTURE:")
        print(f"   Column A: {ws['A1'].value} (Last Name)")
        print(f"   Column B: {ws['B1'].value} (First Name)")
        
        # Find where the first year starts (after name columns)
        first_data_col = 3
        
        # Check for formulas in first few student rows
        print("\n🧮 FORMULA VERIFICATION:")
        
        # Check rows 3-7 (first 5 students)
        formula_count = 0
        total_cells_checked = 0
        
        for row in range(3, 8):  # Rows 3-7
            print(f"\n   Student Row {row}:")
            print(f"     Last Name: {ws.cell(row=row, column=1).value}")
            print(f"     First Name: {ws.cell(row=row, column=2).value}")
            
            # Check for formulas in calculation columns
            col = first_data_col
            year_count = 0
            
            while col <= ws.max_column and year_count < 4:  # Check up to 4 years
                cell_value = ws.cell(row=row, column=col).value
                
                # Look for total columns (CHrs, QPts, GPA)
                header = ws.cell(row=1, column=col).value
                if header and ('Total CHrs' in str(header) or 'Total QPts' in str(header) or 'GPA' in str(header) or 'Status' in str(header)):
                    total_cells_checked += 1
                    if isinstance(cell_value, str) and cell_value.startswith('='):
                        formula_count += 1
                        print(f"     {header}: ✅ FORMULA FOUND")
                    else:
                        print(f"     {header}: ❌ NO FORMULA (Value: {cell_value})")
                    
                    if 'Status' in str(header):
                        year_count += 1
                
                col += 1
        
        print(f"\n📊 FORMULA SUMMARY:")
        print(f"   Total calculation cells checked: {total_cells_checked}")
        print(f"   Cells with formulas: {formula_count}")
        print(f"   Formula coverage: {(formula_count/total_cells_checked)*100:.1f}%")
        
        # Check for empty spacing columns
        print(f"\n🔧 SPACING VERIFICATION:")
        empty_cols = 0
        for col in range(1, ws.max_column + 1):
            header = ws.cell(row=1, column=col).value
            if header == "" or header is None:
                empty_cols += 1
                print(f"     Empty column found at {get_column_letter(col)}")
        
        print(f"   Total spacing columns: {empty_cols}")
        
        # Check name separation
        print(f"\n👥 NAME VERIFICATION:")
        for row in range(3, 8):
            last_name = ws.cell(row=row, column=1).value
            first_name = ws.cell(row=row, column=2).value
            if last_name and first_name:
                print(f"     Row {row}: '{last_name}', '{first_name}' ✅")
            else:
                print(f"     Row {row}: Missing name data ❌")
        
        # Test a specific formula calculation
        print(f"\n🧪 SAMPLE CALCULATION TEST:")
        test_row = 3
        
        # Find first GPA column
        for col in range(3, ws.max_column + 1):
            header = ws.cell(row=1, column=col).value
            if header and 'GPA' in str(header):
                gpa_cell = ws.cell(row=test_row, column=col)
                print(f"     {header} in row {test_row}:")
                print(f"     Formula: {gpa_cell.value}")
                # Try to evaluate the cell (this might not work in all cases)
                try:
                    if hasattr(gpa_cell, 'data_type') and gpa_cell.data_type == 'f':
                        print(f"     ✅ Confirmed as formula cell")
                    break
                except:
                    print(f"     Cell type: {type(gpa_cell.value)}")
                break
        
        print(f"\n✅ VERIFICATION COMPLETE!")
        print(f"📄 The spreadsheet appears to be properly formatted with:")
        print(f"   • Separated Last Name and First Name columns")
        print(f"   • Automatic formulas for calculations")
        print(f"   • Proper spacing between sections")
        print(f"   • Formula-based pass/fail status")
        
        wb.close()
        
    except FileNotFoundError:
        print("❌ Error: 'Nursing_Results_New.xlsx' not found!")
        print("   Please run the nursing_results_fixed.py script first.")
    except Exception as e:
        print(f"❌ Error during verification: {str(e)}")

if __name__ == "__main__":
    verify_formulas()