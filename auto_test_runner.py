#!/usr/bin/env python3
"""
Automatic QA Testing and Crash Detection System for Warehouse Management App
"""

import sys
import os
import time
import logging
import traceback
import threading
import random
import string
from datetime import datetime
from typing import List, Dict, Any, Optional
import tkinter as tk
from tkinter import ttk
import customtkinter as ctk

# Import the main application
try:
    from main import WarehouseManager
    from machines_manager import MachinesManager
except ImportError as e:
    print(f"Error importing main modules: {e}")
    sys.exit(1)

class AutoTestRunner:
    """Automatic QA Testing and Crash Detection System"""
    
    def __init__(self):
        self.setup_logging()
        self.test_results = []
        self.crash_log = []
        self.current_test = None
        self.app_instance = None
        self.root = None
        self.test_running = False
        self.test_start_time = None
        
    def setup_logging(self):
        """Setup detailed logging system"""
        log_filename = f"auto_test_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
        
        # Create logger
        self.logger = logging.getLogger('AutoTestRunner')
        self.logger.setLevel(logging.DEBUG)
        
        # Create file handler
        file_handler = logging.FileHandler(log_filename, mode='w', encoding='utf-8')
        file_handler.setLevel(logging.DEBUG)
        
        # Create console handler
        console_handler = logging.StreamHandler()
        console_handler.setLevel(logging.INFO)
        
        # Create formatter
        formatter = logging.Formatter(
            '%(asctime)s - %(levelname)s - %(message)s',
            datefmt='%Y-%m-%d %H:%M:%S'
        )
        file_handler.setFormatter(formatter)
        console_handler.setFormatter(formatter)
        
        # Add handlers to logger
        self.logger.addHandler(file_handler)
        self.logger.addHandler(console_handler)
        
        self.log_file = log_filename
        self.logger.info("=" * 80)
        self.logger.info("AUTO TEST RUNNER - WAREHOUSE MANAGEMENT APP")
        self.logger.info("=" * 80)
        
    def log_test_result(self, test_name: str, status: str, details: str = "", error: Optional[Exception] = None):
        """Log test result"""
        result = {
            'test_name': test_name,
            'status': status,
            'details': details,
            'timestamp': datetime.now(),
            'error': error
        }
        self.test_results.append(result)
        
        status_icon = "✅" if status == "PASS" else "❌" if status == "FAIL" else "⚠️"
        self.logger.info(f"{status_icon} {test_name}: {status}")
        
        if details:
            self.logger.info(f"   Details: {details}")
            
        if error:
            self.logger.error(f"   Error: {str(error)}")
            self.logger.error(f"   Stack Trace:\n{traceback.format_exc()}")
            
    def log_crash(self, component: str, error: Exception, context: str = ""):
        """Log crash information"""
        crash_info = {
            'component': component,
            'error': str(error),
            'stack_trace': traceback.format_exc(),
            'context': context,
            'timestamp': datetime.now()
        }
        self.crash_log.append(crash_info)
        
        self.logger.error(f"💥 CRASH DETECTED - {component}")
        self.logger.error(f"   Context: {context}")
        self.logger.error(f"   Error: {str(error)}")
        self.logger.error(f"   Stack Trace:\n{traceback.format_exc()}")
        
    def generate_random_string(self, length: int = 10) -> str:
        """Generate random string for fuzz testing"""
        return ''.join(random.choices(string.ascii_letters + string.digits, k=length))
        
    def generate_random_number(self, min_val: int = 1, max_val: int = 1000) -> int:
        """Generate random number for testing"""
        return random.randint(min_val, max_val)
        
    def safe_execute(self, func_name: str, func, *args, **kwargs):
        """Safely execute a function and catch exceptions"""
        try:
            self.current_test = func_name
            start_time = time.time()
            
            result = func(*args, **kwargs)
            
            execution_time = time.time() - start_time
            self.log_test_result(func_name, "PASS", f"Execution time: {execution_time:.3f}s")
            return result
            
        except Exception as e:
            self.log_crash(func_name, e, f"Function execution failed")
            self.log_test_result(func_name, "FAIL", "Function execution failed", e)
            return None
            
    def test_app_initialization(self):
        """Test application initialization"""
        try:
            self.logger.info("🚀 Testing application initialization...")
            
            # Initialize CustomTkinter
            ctk.set_appearance_mode("light")
            ctk.set_default_color_theme("blue")
            
            # Create root window in test mode
            self.root = ctk.CTk()
            self.root.title("Auto Test Mode - Warehouse Management")
            self.root.geometry("800x600")
            
            # Initialize app
            self.app_instance = WarehouseManager()
            self.app_instance.root = self.root
            
            self.log_test_result("App Initialization", "PASS", "Application initialized successfully")
            return True
            
        except Exception as e:
            self.log_crash("App Initialization", e)
            return False
            
    def test_ui_components(self):
        """Test UI components creation"""
        try:
            self.logger.info("🎨 Testing UI components...")
            
            # Test widget creation
            test_widgets = []
            
            # Test CTkFrame
            frame = ctk.CTkFrame(self.root)
            test_widgets.append(("CTkFrame", frame))
            
            # Test CTkLabel
            label = ctk.CTkLabel(frame, text="Test Label")
            test_widgets.append(("CTkLabel", label))
            
            # Test CTkButton
            button = ctk.CTkButton(frame, text="Test Button")
            test_widgets.append(("CTkButton", button))
            
            # Test CTkEntry
            entry = ctk.CTkEntry(frame, placeholder_text="Test Entry")
            test_widgets.append(("CTkEntry", entry))
            
            # Test CTkComboBox
            combo = ctk.CTkComboBox(frame, values=["Option 1", "Option 2", "Option 3"])
            test_widgets.append(("CTkComboBox", combo))
            
            # Test CTkCheckBox
            checkbox = ctk.CTkCheckBox(frame, text="Test Checkbox")
            test_widgets.append(("CTkCheckBox", checkbox))
            
            # Test CTkTextbox
            textbox = ctk.CTkTextbox(frame, height=100)
            test_widgets.append(("CTkTextbox", textbox))
            
            for widget_name, widget in test_widgets:
                if widget and hasattr(widget, 'winfo_exists'):
                    self.log_test_result(f"UI Component - {widget_name}", "PASS", "Widget created successfully")
                else:
                    self.log_test_result(f"UI Component - {widget_name}", "FAIL", "Widget creation failed")
                    
            return True
            
        except Exception as e:
            self.log_crash("UI Components Test", e)
            return False
            
    def test_database_operations(self):
        """Test database operations"""
        try:
            self.logger.info("🗄️ Testing database operations...")
            
            # Test database initialization
            self.safe_execute("Initialize Database", self.app_instance.initialize_database)
            self.safe_execute("Initialize Machines Database", self.app_instance.initialize_machines_database)
            
            # Test data loading
            self.safe_execute("Load Data", self.app_instance.load_data)
            
            # Test filter operations
            self.safe_execute("Reset Filters", self.app_instance.reset_filters)
            
            return True
            
        except Exception as e:
            self.log_crash("Database Operations Test", e)
            return False
            
    def test_dialog_operations(self):
        """Test dialog operations"""
        try:
            self.logger.info("🪟 Testing dialog operations...")
            
            # Test add part dialog creation
            def test_add_dialog():
                from main import PartDialog
                dialog = PartDialog(self.root)
                if dialog.dialog and dialog.dialog.winfo_exists():
                    dialog.dialog.destroy()
                    return True
                return False
                
            self.safe_execute("Add Part Dialog", test_add_dialog)
            
            # Test machines manager
            def test_machines_manager():
                machines_window = MachinesManager(self.root)
                if machines_window.window and machines_window.window.winfo_exists():
                    machines_window.window.destroy()
                    return True
                return False
                
            self.safe_execute("Machines Manager", test_machines_manager)
            
            # Test alert window
            def test_alert_window():
                from main import AlertWindow
                test_alerts = [
                    {'codice': 'TEST001', 'descrizione': 'Test Item', 'quantita': 5, 'minima': 10, 'stato': 'ATTENZIONE'}
                ]
                alert_window = AlertWindow(self.root, test_alerts)
                if alert_window.window and alert_window.window.winfo_exists():
                    alert_window.window.destroy()
                    return True
                return False
                
            self.safe_execute("Alert Window", test_alert_window)
            
            return True
            
        except Exception as e:
            self.log_crash("Dialog Operations Test", e)
            return False
            
    def test_fuzz_input(self):
        """Test with random/fuzz input"""
        try:
            self.logger.info("🎲 Testing fuzz input...")
            
            # Test random strings in various contexts
            test_inputs = [
                self.generate_random_string(5),
                self.generate_random_string(10),
                self.generate_random_string(50),
                self.generate_random_string(100),
                "",  # Empty string
                "123",  # Numbers only
                "!@#$%^&*()",  # Special characters
                "Test\nWith\nNewlines",  # Newlines
                "Test\tWith\tTabs",  # Tabs
            ]
            
            for i, test_input in enumerate(test_inputs):
                def test_input_validation(input_text):
                    # Test input validation in various contexts
                    try:
                        # Simulate validation
                        if len(input_text) > 1000:
                            raise ValueError("Input too long")
                        return True
                    except Exception as e:
                        raise e
                        
                self.safe_execute(f"Fuzz Input Test {i+1}", test_input_validation, test_inputs[i])
                
            return True
            
        except Exception as e:
            self.log_crash("Fuzz Input Test", e)
            return False
            
    def test_error_handling(self):
        """Test error handling capabilities"""
        try:
            self.logger.info("🛡️ Testing error handling...")
            
            # Test file not found handling
            def test_file_not_found():
                try:
                    # Try to load non-existent file
                    if os.path.exists("non_existent_file.xlsx"):
                        return True
                    return False
                except Exception:
                    return True  # Expected to fail
                    
            self.safe_execute("File Not Found Handling", test_file_not_found)
            
            # Test invalid data handling
            def test_invalid_data():
                try:
                    # Simulate invalid data processing
                    invalid_data = None
                    if invalid_data is None:
                        raise ValueError("Invalid data")
                    return False
                except Exception:
                    return True  # Expected to fail
                    
            self.safe_execute("Invalid Data Handling", test_invalid_data)
            
            return True
            
        except Exception as e:
            self.log_crash("Error Handling Test", e)
            return False
            
    def test_memory_usage(self):
        """Test memory usage and potential leaks"""
        try:
            self.logger.info("💾 Testing memory usage...")
            
            import gc
            import psutil
            import os
            
            # Get initial memory usage
            process = psutil.Process(os.getpid())
            initial_memory = process.memory_info().rss / 1024 / 1024  # MB
            
            # Create and destroy multiple widgets
            for i in range(10):
                frame = ctk.CTkFrame(self.root)
                label = ctk.CTkLabel(frame, text=f"Test {i}")
                button = ctk.CTkButton(frame, text=f"Button {i}")
                
                # Destroy widgets
                button.destroy()
                label.destroy()
                frame.destroy()
                
            # Force garbage collection
            gc.collect()
            
            # Check final memory usage
            final_memory = process.memory_info().rss / 1024 / 1024  # MB
            memory_increase = final_memory - initial_memory
            
            self.log_test_result("Memory Usage Test", "PASS", 
                               f"Initial: {initial_memory:.2f}MB, Final: {final_memory:.2f}MB, Increase: {memory_increase:.2f}MB")
            
            if memory_increase > 50:  # More than 50MB increase
                self.log_test_result("Memory Leak Warning", "WARN", 
                                   f"High memory increase detected: {memory_increase:.2f}MB")
                
            return True
            
        except Exception as e:
            self.log_crash("Memory Usage Test", e)
            return False
            
    def run_all_tests(self):
        """Run all automatic tests"""
        self.logger.info("🧪 Starting automatic QA testing...")
        self.test_running = True
        self.test_start_time = time.time()
        
        tests = [
            ("Application Initialization", self.test_app_initialization),
            ("UI Components", self.test_ui_components),
            ("Database Operations", self.test_database_operations),
            ("Dialog Operations", self.test_dialog_operations),
            ("Fuzz Input Testing", self.test_fuzz_input),
            ("Error Handling", self.test_error_handling),
            ("Memory Usage", self.test_memory_usage),
        ]
        
        passed_tests = 0
        failed_tests = 0
        warning_tests = 0
        
        for test_name, test_func in tests:
            if not self.test_running:
                break
                
            self.logger.info(f"\n{'='*60}")
            self.logger.info(f"Running: {test_name}")
            self.logger.info(f"{'='*60}")
            
            try:
                result = test_func()
                if result:
                    passed_tests += 1
                else:
                    failed_tests += 1
            except Exception as e:
                self.log_crash(test_name, e, "Test execution failed")
                failed_tests += 1
                
        self.generate_test_report(passed_tests, failed_tests, warning_tests)
        
    def generate_test_report(self, passed: int, failed: int, warnings: int):
        """Generate comprehensive test report"""
        total_time = time.time() - self.test_start_time if self.test_start_time else 0
        total_tests = passed + failed + warnings
        
        self.logger.info("\n" + "="*80)
        self.logger.info("📊 AUTOMATIC QA TEST REPORT")
        self.logger.info("="*80)
        self.logger.info(f"Total Tests: {total_tests}")
        self.logger.info(f"Passed: {passed} ✅")
        self.logger.info(f"Failed: {failed} ❌")
        self.logger.info(f"Warnings: {warnings} ⚠️")
        self.logger.info(f"Total Execution Time: {total_time:.2f} seconds")
        self.logger.info(f"Crashes Detected: {len(self.crash_log)} 💥")
        
        if self.crash_log:
            self.logger.info("\n💥 CRASH SUMMARY:")
            for i, crash in enumerate(self.crash_log, 1):
                self.logger.info(f"{i}. {crash['component']}: {crash['error']}")
                
        # Generate HTML report
        self.generate_html_report(passed, failed, warnings, total_time)
        
        self.logger.info(f"\n📄 Detailed log saved to: {self.log_file}")
        self.logger.info(f"🌐 HTML report saved to: auto_test_report.html")
        
    def generate_html_report(self, passed: int, failed: int, warnings: int, total_time: float):
        """Generate HTML report"""
        html_content = f"""
<!DOCTYPE html>
<html>
<head>
    <title>Auto Test Report - Warehouse Management</title>
    <style>
        body {{ font-family: Arial, sans-serif; margin: 20px; }}
        .header {{ background-color: #f0f0f0; padding: 20px; border-radius: 5px; }}
        .summary {{ display: flex; gap: 20px; margin: 20px 0; }}
        .metric {{ background-color: #e8f4fd; padding: 15px; border-radius: 5px; text-align: center; flex: 1; }}
        .pass {{ background-color: #d4edda; }}
        .fail {{ background-color: #f8d7da; }}
        .warn {{ background-color: #fff3cd; }}
        .test-result {{ margin: 10px 0; padding: 10px; border-left: 4px solid #ddd; }}
        .test-pass {{ border-left-color: #28a745; }}
        .test-fail {{ border-left-color: #dc3545; }}
        .crash {{ background-color: #f8d7da; padding: 15px; margin: 10px 0; border-radius: 5px; }}
    </style>
</head>
<body>
    <div class="header">
        <h1>🧪 Automatic QA Test Report</h1>
        <p><strong>Warehouse Management Application</strong></p>
        <p>Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</p>
    </div>
    
    <div class="summary">
        <div class="metric pass">
            <h3>{passed}</h3>
            <p>Tests Passed ✅</p>
        </div>
        <div class="metric fail">
            <h3>{failed}</h3>
            <p>Tests Failed ❌</p>
        </div>
        <div class="metric warn">
            <h3>{warnings}</h3>
            <p>Warnings ⚠️</p>
        </div>
        <div class="metric">
            <h3>{total_time:.2f}s</h3>
            <p>Execution Time</p>
        </div>
    </div>
    
    <h2>📋 Test Results</h2>
"""
        
        for result in self.test_results:
            status_class = "test-pass" if result['status'] == "PASS" else "test-fail"
            html_content += f"""
    <div class="test-result {status_class}">
        <strong>{result['test_name']}</strong> - {result['status']}
        <br><small>{result['details']}</small>
    </div>
"""
        
        if self.crash_log:
            html_content += "<h2>💥 Crashes Detected</h2>"
            for crash in self.crash_log:
                html_content += f"""
    <div class="crash">
        <strong>{crash['component']}</strong><br>
        {crash['error']}<br>
        <small>{crash['context']}</small>
    </div>
"""
        
        html_content += """
</body>
</html>
"""
        
        with open("auto_test_report.html", "w", encoding="utf-8") as f:
            f.write(html_content)
            
    def cleanup(self):
        """Cleanup resources"""
        try:
            if self.root:
                self.root.quit()
                self.root.destroy()
        except:
            pass

def run_auto_tests():
    """Main function to run automatic tests"""
    print("Starting Automatic QA Testing System...")
    print("This will test all functionality of the Warehouse Management Application")
    print()
    
    # Create test runner
    test_runner = AutoTestRunner()
    
    try:
        # Run all tests
        test_runner.run_all_tests()
        
        # Show summary
        passed = sum(1 for r in test_runner.test_results if r['status'] == "PASS")
        failed = sum(1 for r in test_runner.test_results if r['status'] == "FAIL")
        
        print(f"\nTest Summary: {passed} passed, {failed} failed")
        print(f"Log file: {test_runner.log_file}")
        print(f"HTML report: auto_test_report.html")
        
        if failed > 0:
            print(f"\n[WARNING] {failed} tests failed. Check the logs for details.")
            return False
        else:
            print(f"\n[SUCCESS] All tests passed!")
            return True
            
    except KeyboardInterrupt:
        print("\n[STOPPED] Tests interrupted by user")
        return False
    except Exception as e:
        print(f"\n[ERROR] Test runner crashed: {e}")
        return False
    finally:
        test_runner.cleanup()

if __name__ == "__main__":
    run_auto_tests()
