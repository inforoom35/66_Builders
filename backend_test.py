#!/usr/bin/env python3
import requests
import sys
import json
from pathlib import Path
from datetime import datetime

class PayBridgeAPITester:
    def __init__(self, base_url="https://davis-bacon-forms.preview.emergentagent.com"):
        self.base_url = base_url
        self.api_url = f"{base_url}/api"
        self.tests_run = 0
        self.tests_passed = 0
        self.session = requests.Session()

    def log_test_result(self, test_name, success, details=""):
        """Log test results"""
        self.tests_run += 1
        if success:
            self.tests_passed += 1
            print(f"✅ PASSED: {test_name}")
        else:
            print(f"❌ FAILED: {test_name}")
        
        if details:
            print(f"   {details}")

    def test_root_endpoint(self):
        """Test GET /api/ returns correct message"""
        try:
            response = self.session.get(f"{self.api_url}/")
            success = (
                response.status_code == 200 and 
                "PayBridge API" in response.json().get("message", "")
            )
            
            if success:
                self.log_test_result("Root endpoint", True, f"Message: {response.json()['message']}")
            else:
                self.log_test_result("Root endpoint", False, f"Status: {response.status_code}, Response: {response.text}")
            
            return success, response.json() if success else {}
            
        except Exception as e:
            self.log_test_result("Root endpoint", False, f"Exception: {str(e)}")
            return False, {}

    def test_upload_timesheet(self):
        """Test POST /api/upload-timesheet"""
        try:
            # Use the sample timesheet file
            timesheet_path = Path("/app/uploads/timesheet_sample.xlsm")
            
            if not timesheet_path.exists():
                self.log_test_result("Upload timesheet", False, "Sample timesheet file not found")
                return False, {}
            
            with open(timesheet_path, "rb") as f:
                files = {"file": (timesheet_path.name, f, "application/vnd.ms-excel.sheet.macroEnabled.12")}
                response = self.session.post(f"{self.api_url}/upload-timesheet", files=files)
            
            success = response.status_code == 200
            
            if success:
                data = response.json()
                projects_count = len(data.get("projects", []))
                week_ending = data.get("week_ending", "")
                self.log_test_result("Upload timesheet", True, 
                    f"Projects detected: {projects_count}, Week ending: {week_ending}")
                return True, data
            else:
                self.log_test_result("Upload timesheet", False, 
                    f"Status: {response.status_code}, Response: {response.text}")
                return False, {}
                
        except Exception as e:
            self.log_test_result("Upload timesheet", False, f"Exception: {str(e)}")
            return False, {}

    def test_upload_template(self):
        """Test POST /api/upload-template"""
        try:
            template_path = Path("/app/uploads/wh347_template.xlsx")
            
            if not template_path.exists():
                self.log_test_result("Upload template", False, "Template file not found")
                return False, {}
            
            with open(template_path, "rb") as f:
                files = {"file": (template_path.name, f, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")}
                response = self.session.post(f"{self.api_url}/upload-template", files=files)
            
            success = response.status_code == 200
            
            if success:
                data = response.json()
                self.log_test_result("Upload template", True, f"Template ID: {data.get('file_id')}")
                return True, data
            else:
                self.log_test_result("Upload template", False, 
                    f"Status: {response.status_code}, Response: {response.text}")
                return False, {}
                
        except Exception as e:
            self.log_test_result("Upload template", False, f"Exception: {str(e)}")
            return False, {}

    def test_generate_wh347(self, timesheet_id, template_id):
        """Test POST /api/generate with query params"""
        try:
            url = f"{self.api_url}/generate?timesheet_id={timesheet_id}&template_id={template_id}"
            response = self.session.post(url)
            
            success = response.status_code == 200
            
            if success:
                data = response.json()
                output_files_count = len(data.get("output_files", []))
                self.log_test_result("Generate WH-347 files", True, 
                    f"Generated {output_files_count} files")
                return True, data
            else:
                self.log_test_result("Generate WH-347 files", False, 
                    f"Status: {response.status_code}, Response: {response.text}")
                return False, {}
                
        except Exception as e:
            self.log_test_result("Generate WH-347 files", False, f"Exception: {str(e)}")
            return False, {}

    def test_download_file(self, filename):
        """Test GET /api/download/{filename}"""
        try:
            response = self.session.get(f"{self.api_url}/download/{filename}")
            
            success = response.status_code == 200
            
            if success:
                content_type = response.headers.get("content-type", "")
                file_size = len(response.content)
                self.log_test_result("Download file", True, 
                    f"File: {filename}, Size: {file_size} bytes, Type: {content_type}")
                return True, response.content
            else:
                self.log_test_result("Download file", False, 
                    f"Status: {response.status_code}, Response: {response.text}")
                return False, b""
                
        except Exception as e:
            self.log_test_result("Download file", False, f"Exception: {str(e)}")
            return False, b""

    def test_status_endpoint(self):
        """Test GET /api/status endpoint"""
        try:
            response = self.session.get(f"{self.api_url}/status")
            success = response.status_code == 200
            
            if success:
                data = response.json()
                self.log_test_result("Status endpoint", True, f"Status: {data.get('status')}")
                return True, data
            else:
                self.log_test_result("Status endpoint", False, 
                    f"Status: {response.status_code}")
                return False, {}
                
        except Exception as e:
            self.log_test_result("Status endpoint", False, f"Exception: {str(e)}")
            return False, {}

    def test_template_status(self):
        """Test GET /api/template-status returns has_default_template: true"""
        try:
            response = self.session.get(f"{self.api_url}/template-status")
            success = response.status_code == 200
            
            if success:
                data = response.json()
                has_default = data.get("has_default_template", False)
                self.log_test_result("Template status endpoint", True, 
                    f"has_default_template: {has_default}")
                return True, data
            else:
                self.log_test_result("Template status endpoint", False, 
                    f"Status: {response.status_code}, Response: {response.text}")
                return False, {}
                
        except Exception as e:
            self.log_test_result("Template status endpoint", False, f"Exception: {str(e)}")
            return False, {}

    def test_generate_without_template_id(self, timesheet_id):
        """Test POST /api/generate without template_id parameter (uses default)"""
        try:
            url = f"{self.api_url}/generate?timesheet_id={timesheet_id}"
            response = self.session.post(url)
            
            success = response.status_code == 200
            
            if success:
                data = response.json()
                output_files_count = len(data.get("output_files", []))
                self.log_test_result("Generate without template_id", True, 
                    f"Generated {output_files_count} files using default template")
                return True, data
            else:
                self.log_test_result("Generate without template_id", False, 
                    f"Status: {response.status_code}, Response: {response.text}")
                return False, {}
                
        except Exception as e:
            self.log_test_result("Generate without template_id", False, f"Exception: {str(e)}")
            return False, {}

    def test_download_all_zip(self, filenames):
        """Test POST /api/download-all returns ZIP file"""
        try:
            response = self.session.post(f"{self.api_url}/download-all", 
                                       json=filenames,
                                       headers={'Content-Type': 'application/json'})
            
            success = response.status_code == 200
            
            if success:
                content_type = response.headers.get("content-type", "")
                file_size = len(response.content)
                is_zip = "zip" in content_type.lower()
                self.log_test_result("Download all ZIP", True, 
                    f"Size: {file_size} bytes, Type: {content_type}, Is ZIP: {is_zip}")
                return True, response.content
            else:
                self.log_test_result("Download all ZIP", False, 
                    f"Status: {response.status_code}, Response: {response.text}")
                return False, b""
                
        except Exception as e:
            self.log_test_result("Download all ZIP", False, f"Exception: {str(e)}")
            return False, b""

    def test_upload_cheatsheet(self):
        """Test POST /api/upload-cheatsheet - NEW FEATURE"""
        try:
            cheatsheet_path = Path("/app/uploads/cheat_sheet.xlsx")
            
            if not cheatsheet_path.exists():
                self.log_test_result("Upload cheatsheet", False, "Cheatsheet file not found")
                return False, {}
            
            with open(cheatsheet_path, "rb") as f:
                files = {"file": (cheatsheet_path.name, f, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")}
                response = self.session.post(f"{self.api_url}/upload-cheatsheet", files=files)
            
            success = response.status_code == 200
            
            if success:
                data = response.json()
                mapping_count = data.get("mapping_count", 0)
                sample_mappings = data.get("sample_mappings", [])
                self.log_test_result("Upload cheatsheet", True, 
                    f"ID: {data.get('file_id')}, Mappings: {mapping_count}, Samples: {len(sample_mappings)}")
                return True, data
            else:
                self.log_test_result("Upload cheatsheet", False, 
                    f"Status: {response.status_code}, Response: {response.text}")
                return False, {}
                
        except Exception as e:
            self.log_test_result("Upload cheatsheet", False, f"Exception: {str(e)}")
            return False, {}

    def test_generate_with_cheatsheet(self, timesheet_id, cheatsheet_id):
        """Test POST /api/generate with cheatsheet_id parameter - NEW FEATURE"""
        try:
            url = f"{self.api_url}/generate?timesheet_id={timesheet_id}&cheatsheet_id={cheatsheet_id}"
            response = self.session.post(url)
            
            success = response.status_code == 200
            
            if success:
                data = response.json()
                output_files_count = len(data.get("output_files", []))
                warnings = data.get("warnings", [])
                
                # Check if "Using custom cheat sheet" warning is present
                cheat_warning_found = any('custom cheat sheet' in warning.lower() for warning in warnings)
                
                self.log_test_result("Generate with cheatsheet", True, 
                    f"Generated {output_files_count} files, Custom cheat sheet warning: {cheat_warning_found}")
                return True, data
            else:
                self.log_test_result("Generate with cheatsheet", False, 
                    f"Status: {response.status_code}, Response: {response.text}")
                return False, {}
                
        except Exception as e:
            self.log_test_result("Generate with cheatsheet", False, f"Exception: {str(e)}")
            return False, {}

def main():
    print("🚀 Starting PayBridge API Tests - Cheatsheet Features Focus")
    print("=" * 60)
    
    tester = PayBridgeAPITester()
    
    # Test 1: Root endpoint
    success, _ = tester.test_root_endpoint()
    if not success:
        print("❌ Root endpoint failed, stopping tests")
        return 1
    
    # Test 2: Status endpoint
    tester.test_status_endpoint()
    
    # Test 3: Template status should show default template exists
    template_status_success, template_status_data = tester.test_template_status()
    if not template_status_success:
        print("❌ Template status failed")
        return 1
    
    has_default_template = template_status_data.get("has_default_template", False)
    if not has_default_template:
        print("❌ Default template should exist but doesn't")
        return 1
    print("✅ Default template confirmed to exist")
    
    # NEW FEATURE TEST 1: Test cheatsheet upload
    cheatsheet_success, cheatsheet_data = tester.test_upload_cheatsheet()
    if not cheatsheet_success:
        print("❌ Cheatsheet upload failed - this is critical for new features")
        return 1
    
    cheatsheet_id = cheatsheet_data.get("file_id")
    mapping_count = cheatsheet_data.get("mapping_count", 0)
    print(f"✅ Cheatsheet uploaded successfully with {mapping_count} mappings")
    
    # Test 4: Upload timesheet
    timesheet_success, timesheet_data = tester.test_upload_timesheet()
    if not timesheet_success:
        print("❌ Timesheet upload failed, cannot proceed with workflow tests")
        print("📊 Test Results Summary:")
        print(f"   Passed: {tester.tests_passed}/{tester.tests_run}")
        return 1
    
    timesheet_id = timesheet_data.get("file_id")
    projects = timesheet_data.get("projects", [])
    
    # NEW FEATURE TEST 2: Generate with cheatsheet_id parameter
    generate_with_cheatsheet_success, generate_with_cheatsheet_data = tester.test_generate_with_cheatsheet(timesheet_id, cheatsheet_id)
    if not generate_with_cheatsheet_success:
        print("❌ Generate with cheatsheet_id failed")
        print("📊 Test Results Summary:")
        print(f"   Passed: {tester.tests_passed}/{tester.tests_run}")
        return 1
    
    # Check if warnings include "Using custom cheat sheet" message
    warnings_with_cheat = generate_with_cheatsheet_data.get("warnings", [])
    cheat_warning_found = any('custom cheat sheet' in warning.lower() for warning in warnings_with_cheat)
    
    if cheat_warning_found:
        print("✅ 'Using custom cheat sheet' warning found in generation response")
    else:
        print("❌ 'Using custom cheat sheet' warning NOT found in response")
        print(f"   Available warnings: {warnings_with_cheat}")
    
    output_files_with_cheat = generate_with_cheatsheet_data.get("output_files", [])
    
    # Test 5: Generate WITHOUT cheatsheet_id (should use default mappings)
    generate_default_success, generate_default_data = tester.test_generate_without_template_id(timesheet_id)
    if not generate_default_success:
        print("❌ Generate without cheatsheet_id failed")
        print("📊 Test Results Summary:")
        print(f"   Passed: {tester.tests_passed}/{tester.tests_run}")
        return 1
    
    output_files_default = generate_default_data.get("output_files", [])
    
    # NEW FEATURE TEST 3: Download all files as ZIP
    if len(output_files_with_cheat) > 1:
        filenames = [f["filename"] for f in output_files_with_cheat]
        download_zip_success, zip_content = tester.test_download_all_zip(filenames)
        if not download_zip_success:
            print("❌ Download all ZIP failed")
        else:
            print("✅ Download all ZIP working correctly")
    
    # Test individual file downloads to verify content
    downloaded_files = []
    for output_file in output_files_with_cheat[:2]:  # Test first 2 files
        filename = output_file.get("filename")
        if filename:
            success, content = tester.test_download_file(filename)
            if success:
                downloaded_files.append((filename, content))
    
    # Print final results
    print("\n" + "=" * 60)
    print("📊 Final Test Results:")
    print(f"   Total Tests: {tester.tests_run}")
    print(f"   Passed: {tester.tests_passed}")
    print(f"   Failed: {tester.tests_run - tester.tests_passed}")
    print(f"   Success Rate: {(tester.tests_passed/tester.tests_run)*100:.1f}%")
    
    # Check for CHEATSHEET FEATURE critical tests
    cheatsheet_features_passed = (
        cheatsheet_success and
        generate_with_cheatsheet_success and
        cheat_warning_found and
        mapping_count > 0
    )
    
    if cheatsheet_features_passed:
        print("✅ Cheatsheet features working correctly!")
        print(f"   - Cheatsheet upload accepts Excel file and returns mapping count ({mapping_count})")
        print(f"   - Generate endpoint accepts optional cheatsheet_id parameter")
        print(f"   - Generation with cheatsheet shows 'Using custom cheat sheet' in warnings")
        print(f"   - Generated {len(output_files_with_cheat)} WH-347 files with custom mappings")
    else:
        print("❌ Cheatsheet features tests failed")
        return 1
    
    return 0 if tester.tests_passed == tester.tests_run else 1

if __name__ == "__main__":
    sys.exit(main())