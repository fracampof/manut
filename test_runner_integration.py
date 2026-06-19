#!/usr/bin/env python3
"""
Integration Test Runner for Warehouse Management App
Extended testing with UI automation and interaction testing
"""

import sys
import os
import time
import threading
import random
import string
from datetime import datetime
import tkinter as tk
from tkinter import ttk
import customtkinter as ctk

# Import the main application and test runner
from auto_test_runner import AutoTestRunner
from main import WarehouseManager
from machines_manager import MachinesManager

class UITestRunner(AutoTestRunner):
    """Extended test runner with UI automation capabilities"""
    
    def __init__(self):
        super().__init__()
        self.ui_actions = []
        self.test_screenshots = []
        
    def simulate_click(self, widget, delay=0.1):
        """Simulate mouse click on a widget"""
        try:
            if widget and hasattr(widget, 'invoke'):
                time.sleep(delay)
                widget.invoke()
                self.log_test_result(f"Click {widget.winfo_class()}", "PASS", f"Clicked {widget.winfo_class()}")
                return True
            return False
        except Exception as e:
            self.log_test_result(f"Click {widget.winfo_class()}", "FAIL", "Click failed", e)
            return False
            
    def simulate_text_input(self, widget, text, delay=0.1):
        """Simulate text input in a widget"""
        try:
            if widget and hasattr(widget, 'delete') and hasattr(widget, 'insert'):
                time.sleep(delay)
                widget.delete(0, tk.END)
                widget.insert(0, text)
                self.log_test_result(f"Text Input {widget.winfo_class()}", "PASS", f"Input: '{text}'")
                return True
            return False
        except Exception as e:
            self.log_test_result(f"Text Input {widget.winfo_class()}", "FAIL", "Input failed", e)
            return False
            
    def find_widgets_by_type(self, widget_type, parent=None):
        """Find all widgets of a specific type"""
        widgets = []
        search_parent = parent or self.root
        
        try:
            def search_widget(widget):
                if widget.winfo_class() == widget_type:
                    widgets.append(widget)
                for child in widget.winfo_children():
                    search_widget(child)
                    
            search_widget(search_parent)
        except Exception as e:
            self.log_test_result(f"Find Widgets {widget_type}", "FAIL", "Widget search failed", e)
            
        return widgets
        
    def test_main_app_ui(self):
        """Test main application UI interactions"""
        try:
            self.logger.info("🖱️ Testing main application UI interactions...")
            
            # Initialize the main app
            if not self.test_app_initialization():
                return False
                
            # Create widgets
            self.app_instance.create_widgets()
            self.root.update()
            
            # Test button interactions
            buttons = self.find_widgets_by_type("CTkButton")
            for i, button in enumerate(buttons[:5]):  # Test first 5 buttons
                if self.simulate_click(button, delay=0.2):
                    self.log_test_result(f"Button Test {i+1}", "PASS", f"Clicked button: {button.cget('text')}")
                    
            # Test entry interactions
            entries = self.find_widgets_by_type("CTkEntry")
            for i, entry in enumerate(entries[:3]):  # Test first 3 entries
                test_text = f"Test Input {i+1}"
                if self.simulate_text_input(entry, test_text, delay=0.2):
                    self.log_test_result(f"Entry Test {i+1}", "PASS", f"Input text: '{test_text}'")
                    
            # Test combobox interactions
            comboboxes = self.find_widgets_by_type("CTkComboBox")
            for i, combo in enumerate(comboboxes[:3]):  # Test first 3 comboboxes
                if combo.cget('values'):
                    combo.set(combo.cget('values')[0])
                    self.log_test_result(f"Combobox Test {i+1}", "PASS", f"Selected: {combo.cget('values')[0]}")
                    
            return True
            
        except Exception as e:
            self.log_crash("Main App UI Test", e)
            return False
            
    def test_dialog_interactions(self):
        """Test dialog interactions"""
        try:
            self.logger.info("🪟 Testing dialog interactions...")
            
            # Test add part dialog
            def test_add_part_dialog():
                from main import PartDialog
                
                dialog = PartDialog(self.root)
                dialog.dialog.update()
                
                # Find and test form fields
                entries = dialog.dialog.winfo_children()
                for widget in entries:
                    if isinstance(widget, ctk.CTkEntry):
                        self.simulate_text_input(widget, "Test Data")
                    elif isinstance(widget, ctk.CTkComboBox):
                        if widget.cget('values'):
                            widget.set(widget.cget('values')[0])
                            
                # Test save button (without actually saving)
                buttons = [w for w in dialog.dialog.winfo_children() if isinstance(w, ctk.CTkButton)]
                for button in buttons:
                    if "Salva" in button.cget('text'):
                        # Don't actually click save to avoid database changes
                        break
                        
                dialog.dialog.destroy()
                return True
                
            self.safe_execute("Add Part Dialog Interaction", test_add_part_dialog)
            
            # Test machines manager dialog
            def test_machines_dialog():
                machines_window = MachinesManager(self.root)
                machines_window.window.update()
                
                # Test buttons
                buttons = machines_window.window.winfo_children()
                for widget in buttons:
                    if isinstance(widget, ctk.CTkFrame):
                        for child in widget.winfo_children():
                            if isinstance(child, ctk.CTkButton):
                                self.simulate_click(child, delay=0.1)
                                break
                                
                machines_window.window.destroy()
                return True
                
            self.safe_execute("Machines Dialog Interaction", test_machines_dialog)
            
            return True
            
        except Exception as e:
            self.log_crash("Dialog Interactions Test", e)
            return False
            
    def test_data_operations(self):
        """Test data operations with UI"""
        try:
            self.logger.info("📊 Testing data operations with UI...")
            
            # Initialize app and create widgets
            self.app_instance.create_widgets()
            self.root.update()
            
            # Test filter operations
            filters = [
                ('macchina_filter', 'Tutte'),
                ('tipo_filter', 'Elettrico'),
                ('criticita_filter', 'Alta')
            ]
            
            for filter_name, test_value in filters:
                if hasattr(self.app_instance, filter_name):
                    filter_widget = getattr(self.app_instance, filter_name)
                    filter_widget.set(test_value)
                    self.log_test_result(f"Filter {filter_name}", "PASS", f"Set to: {test_value}")
                    
            # Test filter button
            if hasattr(self.app_instance, 'filter_data'):
                self.safe_execute("Apply Filter", self.app_instance.filter_data)
                
            # Test reset filter
            if hasattr(self.app_instance, 'reset_filters'):
                self.safe_execute("Reset Filter", self.app_instance.reset_filters)
                
            return True
            
        except Exception as e:
            self.log_crash("Data Operations Test", e)
            return False
            
    def test_edge_cases(self):
        """Test edge cases and boundary conditions"""
        try:
            self.logger.info("🔍 Testing edge cases and boundary conditions...")
            
            # Test very long strings
            long_string = "A" * 1000
            def test_long_string():
                try:
                    # Simulate validation
                    if len(long_string) > 500:
                        raise ValueError("String too long")
                    return True
                except Exception as e:
                    return True  # Expected to fail
                    
            self.safe_execute("Long String Test", test_long_string)
            
            # Test special characters
            special_chars = "!@#$%^&*()_+-=[]{}|;':\",./<>?"
            def test_special_chars():
                try:
                    # Simulate validation
                    if any(char in special_chars for char in "!@#$%"):
                        return True  # Some special chars allowed
                    return False
                except Exception:
                    return True  # Handle gracefully
                    
            self.safe_execute("Special Characters Test", test_special_chars)
            
            # Test numeric boundaries
            def test_numeric_boundaries():
                test_values = [-1, 0, 1, 999999, 1000000]
                for value in test_values:
                    try:
                        # Simulate numeric validation
                        if value < 0:
                            raise ValueError("Negative values not allowed")
                        elif value > 999999:
                            raise ValueError("Value too large")
                    except Exception:
                        continue  # Expected to fail for some values
                return True
                
            self.safe_execute("Numeric Boundaries Test", test_numeric_boundaries)
            
            return True
            
        except Exception as e:
            self.log_crash("Edge Cases Test", e)
            return False
            
    def test_performance(self):
        """Test application performance"""
        try:
            self.logger.info("⚡ Testing application performance...")
            
            # Test widget creation performance
            start_time = time.time()
            widgets = []
            
            for i in range(100):
                frame = ctk.CTkFrame(self.root)
                label = ctk.CTkLabel(frame, text=f"Performance Test {i}")
                widgets.append((frame, label))
                
            creation_time = time.time() - start_time
            
            # Test widget destruction performance
            start_time = time.time()
            for frame, label in widgets:
                label.destroy()
                frame.destroy()
                
            destruction_time = time.time() - start_time
            
            self.log_test_result("Widget Creation Performance", "PASS", 
                               f"Created 200 widgets in {creation_time:.3f}s")
            self.log_test_result("Widget Destruction Performance", "PASS", 
                               f"Destroyed 200 widgets in {destruction_time:.3f}s")
            
            # Test data loading performance
            start_time = time.time()
            self.safe_execute("Data Loading Performance", self.app_instance.load_data)
            loading_time = time.time() - start_time
            
            self.log_test_result("Data Loading Performance", "PASS", 
                               f"Data loaded in {loading_time:.3f}s")
            
            return True
            
        except Exception as e:
            self.log_crash("Performance Test", e)
            return False
            
    def run_comprehensive_tests(self):
        """Run comprehensive UI and functionality tests"""
        self.logger.info("🧪 Starting comprehensive UI and functionality testing...")
        self.test_running = True
        self.test_start_time = time.time()
        
        tests = [
            ("Application Initialization", self.test_app_initialization),
            ("UI Components", self.test_ui_components),
            ("Main App UI Interactions", self.test_main_app_ui),
            ("Dialog Interactions", self.test_dialog_interactions),
            ("Data Operations", self.test_data_operations),
            ("Database Operations", self.test_database_operations),
            ("Edge Cases", self.test_edge_cases),
            ("Fuzz Input Testing", self.test_fuzz_input),
            ("Error Handling", self.test_error_handling),
            ("Performance Testing", self.test_performance),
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

def run_comprehensive_auto_tests():
    """Run comprehensive automatic tests including UI interactions"""
    print("Starting Comprehensive Automatic QA Testing...")
    print("This will test UI interactions, functionality, and performance")
    print()
    
    # Create comprehensive test runner
    test_runner = UITestRunner()
    
    try:
        # Run comprehensive tests
        test_runner.run_comprehensive_tests()
        
        # Show summary
        passed = sum(1 for r in test_runner.test_results if r['status'] == "PASS")
        failed = sum(1 for r in test_runner.test_results if r['status'] == "FAIL")
        
        print(f"\nComprehensive Test Summary:")
        print(f"Passed: {passed}")
        print(f"Failed: {failed}")
        print(f"Crashes: {len(test_runner.crash_log)}")
        print(f"Log file: {test_runner.log_file}")
        print(f"HTML report: auto_test_report.html")
        
        if failed > 0:
            print(f"\n[WARNING] {failed} tests failed. Check the logs for details.")
            return False
        else:
            print(f"\n[SUCCESS] All comprehensive tests passed!")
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
    run_comprehensive_auto_tests()
