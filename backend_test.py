#!/usr/bin/env python3

import requests
import sys
import json
import io
import zipfile
from datetime import datetime
from openpyxl import Workbook
import tempfile
import os

class TiPackAPITester:
    def __init__(self, base_url="https://tipack-manager.preview.emergentagent.com"):
        self.base_url = base_url
        self.api_url = f"{base_url}/api"
        self.admin_token = None
        self.user_token = None
        self.test_user = f"testuser_{datetime.now().strftime('%H%M%S')}"
        self.test_task_id = None
        self.tests_run = 0
        self.tests_passed = 0
        self.failed_tests = []

    def log_test(self, name, success, details=""):
        """Log test results"""
        self.tests_run += 1
        if success:
            self.tests_passed += 1
            print(f"✅ {name}")
        else:
            print(f"❌ {name} - {details}")
            self.failed_tests.append({"test": name, "error": details})

    def make_request(self, method, endpoint, data=None, files=None, token=None, expected_status=200):
        """Make HTTP request with error handling"""
        url = f"{self.api_url}/{endpoint}"
        headers = {'Content-Type': 'application/json'} if not files else {}
        
        if token:
            headers['Authorization'] = f'Bearer {token}'

        try:
            if method == 'GET':
                response = requests.get(url, headers=headers)
            elif method == 'POST':
                if files:
                    headers.pop('Content-Type', None)  # Let requests set it for multipart
                    response = requests.post(url, files=files, headers=headers)
                else:
                    response = requests.post(url, json=data, headers=headers)
            elif method == 'PUT':
                response = requests.put(url, json=data, headers=headers)
            elif method == 'DELETE':
                response = requests.delete(url, headers=headers)

            success = response.status_code == expected_status
            return success, response.json() if response.content else {}, response.status_code

        except Exception as e:
            return False, {"error": str(e)}, 0

    def test_admin_login(self):
        """Test admin login"""
        success, response, status = self.make_request(
            'POST', 'auth/login',
            data={"username": "admin", "password": "admin"}
        )
        
        if success and 'token' in response:
            self.admin_token = response['token']
            self.log_test("Admin Login", True)
            return True
        else:
            self.log_test("Admin Login", False, f"Status: {status}, Response: {response}")
            return False

    def test_auth_me(self):
        """Test get current user info"""
        success, response, status = self.make_request(
            'GET', 'auth/me', token=self.admin_token
        )
        
        expected = response.get('username') == 'admin' and response.get('role') == 'admin'
        self.log_test("Get Current User", success and expected, 
                     f"Expected admin user, got: {response}")

    def test_create_user(self):
        """Test creating a new user"""
        success, response, status = self.make_request(
            'POST', 'users',
            data={"username": self.test_user, "password": "testpass123"},
            token=self.admin_token,
            expected_status=200
        )
        
        self.log_test("Create User", success, f"Status: {status}, Response: {response}")
        return success

    def test_get_users(self):
        """Test getting all users"""
        success, response, status = self.make_request(
            'GET', 'users', token=self.admin_token
        )
        
        has_admin = any(user.get('username') == 'admin' for user in response) if isinstance(response, list) else False
        has_test_user = any(user.get('username') == self.test_user for user in response) if isinstance(response, list) else False
        
        self.log_test("Get Users", success and has_admin and has_test_user,
                     f"Admin found: {has_admin}, Test user found: {has_test_user}")

    def test_change_password(self):
        """Test changing user password"""
        success, response, status = self.make_request(
            'POST', 'users/change-password',
            data={"username": self.test_user, "new_password": "newpass123"},
            token=self.admin_token
        )
        
        self.log_test("Change Password", success, f"Status: {status}, Response: {response}")

    def test_user_login(self):
        """Test user login with new password"""
        success, response, status = self.make_request(
            'POST', 'auth/login',
            data={"username": self.test_user, "password": "newpass123"}
        )
        
        if success and 'token' in response:
            self.user_token = response['token']
            self.log_test("User Login", True)
            return True
        else:
            self.log_test("User Login", False, f"Status: {status}, Response: {response}")
            return False

    def create_test_zip(self):
        """Create a test ZIP file with sample images"""
        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, 'w') as zip_file:
            # Create simple SVG images for testing
            for sku in ['TEST001', 'TEST002', 'TEST003']:
                svg_content = f'''<?xml version="1.0" encoding="UTF-8"?>
<svg width="200" height="200" xmlns="http://www.w3.org/2000/svg">
  <rect width="200" height="200" fill="#f0f0f0"/>
  <text x="100" y="100" text-anchor="middle" font-size="16" fill="#333">{sku}</text>
</svg>'''
                zip_file.writestr(f"{sku}.jpg", svg_content.encode())
        
        zip_buffer.seek(0)
        return zip_buffer

    def test_upload_photos(self):
        """Test photo upload"""
        zip_file = self.create_test_zip()
        
        success, response, status = self.make_request(
            'POST', 'photos/upload',
            files={'file': ('test_photos.zip', zip_file, 'application/zip')},
            token=self.admin_token
        )
        
        self.log_test("Upload Photos", success, f"Status: {status}, Response: {response}")
        return success

    def create_test_excel(self):
        """Create a test Excel file with sample products"""
        wb = Workbook()
        ws = wb.active
        
        # Headers
        ws['A1'] = 'SKU'
        ws['B1'] = 'Name'
        ws['C1'] = 'Code'
        ws['D1'] = 'Quantity'
        
        # Sample data
        products = [
            ('TEST001', 'Test Product 1', 'ABCD1234', 5),
            ('TEST002', 'Test Product 2', 'EFGH5678', 3),
            ('TEST003', 'Test Product 3', 'IJKL9012', 7)
        ]
        
        for i, (sku, name, code, qty) in enumerate(products, 2):
            ws[f'A{i}'] = sku
            ws[f'B{i}'] = name
            ws[f'C{i}'] = code
            ws[f'D{i}'] = qty
        
        excel_buffer = io.BytesIO()
        wb.save(excel_buffer)
        excel_buffer.seek(0)
        return excel_buffer

    def test_upload_task(self):
        """Test task upload"""
        excel_file = self.create_test_excel()
        
        success, response, status = self.make_request(
            'POST', 'tasks/upload',
            files={'file': ('test_task.xlsx', excel_file, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')},
            token=self.admin_token
        )
        
        if success and 'task_id' in response:
            self.test_task_id = response['task_id']
            self.log_test("Upload Task", True)
            return True
        else:
            self.log_test("Upload Task", False, f"Status: {status}, Response: {response}")
            return False

    def test_get_tasks(self):
        """Test getting all tasks"""
        success, response, status = self.make_request(
            'GET', 'tasks', token=self.user_token
        )
        
        has_test_task = any(task.get('task_id') == self.test_task_id for task in response) if isinstance(response, list) else False
        self.log_test("Get Tasks", success and has_test_task,
                     f"Test task found: {has_test_task}")

    def test_get_task_details(self):
        """Test getting specific task details"""
        if not self.test_task_id:
            self.log_test("Get Task Details", False, "No test task ID available")
            return False
            
        success, response, status = self.make_request(
            'GET', f'tasks/{self.test_task_id}', token=self.user_token
        )
        
        has_products = 'products' in response and len(response.get('products', [])) > 0
        self.log_test("Get Task Details", success and has_products,
                     f"Task has products: {has_products}")

    def test_update_product_status(self):
        """Test updating product status"""
        if not self.test_task_id:
            self.log_test("Update Product Status", False, "No test task ID available")
            return False
            
        success, response, status = self.make_request(
            'PUT', f'tasks/{self.test_task_id}/products/0',
            data={"status": "completed", "completed_by": self.test_user},
            token=self.user_token
        )
        
        self.log_test("Update Product Status", success, f"Status: {status}, Response: {response}")

    def test_get_photo(self):
        """Test getting photo info"""
        success, response, status = self.make_request(
            'GET', 'photos/TEST001', token=self.user_token
        )
        
        self.log_test("Get Photo Info", success, f"Status: {status}, Response: {response}")

    def test_delete_user(self):
        """Test deleting user (cleanup)"""
        success, response, status = self.make_request(
            'DELETE', f'users/{self.test_user}', token=self.admin_token
        )
        
        self.log_test("Delete User", success, f"Status: {status}, Response: {response}")

    def run_all_tests(self):
        """Run all tests in sequence"""
        print("🚀 Starting TiPack API Tests...")
        print(f"Testing against: {self.base_url}")
        print("=" * 50)

        # Authentication tests
        if not self.test_admin_login():
            print("❌ Admin login failed - stopping tests")
            return False

        self.test_auth_me()

        # User management tests
        if self.test_create_user():
            self.test_get_users()
            self.test_change_password()
            
            if self.test_user_login():
                # File upload tests
                self.test_upload_photos()
                
                if self.test_upload_task():
                    # Task management tests
                    self.test_get_tasks()
                    self.test_get_task_details()
                    self.test_update_product_status()
                
                # Photo tests
                self.test_get_photo()
            
            # Cleanup
            self.test_delete_user()

        # Print results
        print("\n" + "=" * 50)
        print(f"📊 Test Results: {self.tests_passed}/{self.tests_run} passed")
        
        if self.failed_tests:
            print("\n❌ Failed Tests:")
            for test in self.failed_tests:
                print(f"  - {test['test']}: {test['error']}")
        
        return self.tests_passed == self.tests_run

def main():
    tester = TiPackAPITester()
    success = tester.run_all_tests()
    return 0 if success else 1

if __name__ == "__main__":
    sys.exit(main())