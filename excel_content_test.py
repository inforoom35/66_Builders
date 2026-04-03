#!/usr/bin/env python3
import requests
import openpyxl
import io
from pathlib import Path

class ExcelContentValidator:
    def __init__(self, base_url="https://davis-bacon-forms.preview.emergentagent.com"):
        self.base_url = base_url
        self.api_url = f"{base_url}/api"
        self.session = requests.Session()

    def download_and_validate_excel(self, filename):
        """Download Excel file and validate specific content requirements."""
        print(f"\n🔍 Validating Excel content: {filename}")
        print("-" * 50)
        
        try:
            # Download file
            response = self.session.get(f"{self.api_url}/download/{filename}")
            if response.status_code != 200:
                print(f"❌ Failed to download {filename}")
                return False
                
            # Load workbook from bytes
            wb = openpyxl.load_workbook(io.BytesIO(response.content))
            ws = wb.active
            
            results = {
                "worker_id_column_k": False,
                "work_week_dates_row_10": False,
                "hourly_wage_column_ac": False,
                "gross_formula_column_af": False
            }
            
            # Check 1: Worker ID in column K (FirstInitialLastName format)
            worker_ids_found = []
            for row in range(12, 28):  # Worker rows typically start at 12
                cell_value = ws[f'K{row}'].value
                if cell_value and isinstance(cell_value, str) and len(cell_value) > 1:
                    worker_ids_found.append(cell_value)
            
            if worker_ids_found:
                # Validate format: FirstInitial + LastName (e.g., JDoe)
                valid_worker_ids = []
                for worker_id in worker_ids_found:
                    if len(worker_id) > 2 and worker_id[0].isupper() and worker_id[1:].isalpha():
                        valid_worker_ids.append(worker_id)
                
                results["worker_id_column_k"] = len(valid_worker_ids) > 0
                print(f"✅ Worker IDs in Column K: {valid_worker_ids}")
            else:
                print("❌ No worker IDs found in Column K")
            
            # Check 2: Work week dates in row 10
            week_dates_found = []
            date_columns = ['S', 'T', 'U', 'V', 'W', 'X', 'Y']  # Fri, Sat, Sun, Mon, Tue, Wed, Thu
            for col in date_columns:
                cell_value = ws[f'{col}10'].value
                if cell_value:
                    week_dates_found.append(f"{col}10={cell_value}")
            
            results["work_week_dates_row_10"] = len(week_dates_found) > 0
            if week_dates_found:
                print(f"✅ Work week dates in Row 10: {week_dates_found}")
            else:
                print("❌ No work week dates found in Row 10")
            
            # Check 3: Hourly wage in column AC
            hourly_wages_found = []
            for row in range(12, 28):  # Worker rows
                cell_value = ws[f'AC{row}'].value
                if cell_value and (isinstance(cell_value, (int, float)) or 
                                 (isinstance(cell_value, str) and cell_value.replace('.', '').isdigit())):
                    hourly_wages_found.append(f"AC{row}={cell_value}")
            
            results["hourly_wage_column_ac"] = len(hourly_wages_found) > 0
            if hourly_wages_found:
                print(f"✅ Hourly wages in Column AC: {hourly_wages_found}")
            else:
                print("❌ No hourly wages found in Column AC")
            
            # Check 4: Gross formula =Z*AC in column AF
            gross_formulas_found = []
            for row in range(12, 28):  # Worker rows
                cell = ws[f'AF{row}']
                if cell.data_type == 'f':  # Formula cell
                    formula = cell.value
                    if formula and 'Z' in formula and 'AC' in formula and '*' in formula:
                        gross_formulas_found.append(f"AF{row}={formula}")
            
            results["gross_formula_column_af"] = len(gross_formulas_found) > 0
            if gross_formulas_found:
                print(f"✅ Gross formulas in Column AF: {gross_formulas_found}")
            else:
                print("❌ No gross formulas (=Z*AC) found in Column AF")
            
            wb.close()
            
            # Summary
            passed_tests = sum(results.values())
            total_tests = len(results)
            print(f"\n📊 Excel Validation Summary:")
            print(f"   Passed: {passed_tests}/{total_tests}")
            print(f"   Success Rate: {(passed_tests/total_tests)*100:.1f}%")
            
            return passed_tests == total_tests
            
        except Exception as e:
            print(f"❌ Error validating Excel content: {str(e)}")
            return False

def main():
    print("🚀 Starting Excel Content Validation")
    print("=" * 60)
    
    validator = ExcelContentValidator()
    
    # Test with a known output file
    test_files = [
        "WH347_6870_Frelinghuysen_Ave_20260103.xlsx",
        "WH347_123_Manchester_St_W_20260103.xlsx"
    ]
    
    overall_success = True
    
    for filename in test_files:
        success = validator.download_and_validate_excel(filename)
        if not success:
            overall_success = False
    
    print("\n" + "=" * 60)
    if overall_success:
        print("✅ All Excel content validation tests passed!")
    else:
        print("❌ Some Excel content validation tests failed")
    
    return 0 if overall_success else 1

if __name__ == "__main__":
    exit(main())