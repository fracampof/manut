#!/usr/bin/env python3
"""
Main Test Runner - Entry point for all automatic testing
"""

import sys
import os
from datetime import datetime

def main():
    """Main entry point for test runner"""
    print("=" * 80)
    print("AUTOMATIC QA TESTING SYSTEM")
    print("Warehouse Management Application")
    print("=" * 80)
    print(f"Started: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print()
    
    # Check if required modules are available
    try:
        import customtkinter
        import pandas
        import openpyxl
        print("[OK] All required modules are available")
    except ImportError as e:
        print(f"[ERROR] Missing required module: {e}")
        print("Please install required packages:")
        print("pip install customtkinter pandas openpyxl")
        return False
    
    print()
    print("Select test mode:")
    print("1. Basic Functionality Tests")
    print("2. Comprehensive UI Tests")
    print("3. Quick Health Check")
    print()
    
    try:
        choice = input("Enter choice (1-3, default=2): ").strip()
        
        if choice == "1":
            print("\n[TEST] Running Basic Functionality Tests...")
            from auto_test_runner import run_auto_tests
            return run_auto_tests()
            
        elif choice == "2":
            print("\n[TEST] Running Comprehensive UI Tests...")
            from test_runner_integration import run_comprehensive_auto_tests
            return run_comprehensive_auto_tests()
            
        elif choice == "3":
            print("\n[TEST] Running Quick Health Check...")
            return run_quick_health_check()
            
        else:  # Default to comprehensive
            print("\n[TEST] Running Comprehensive UI Tests (default)...")
            from test_runner_integration import run_comprehensive_auto_tests
            return run_comprehensive_auto_tests()
            
    except KeyboardInterrupt:
        print("\n[STOPPED] Tests interrupted by user")
        return False
    except Exception as e:
        print(f"\n[ERROR] Test runner failed: {e}")
        return False

def run_quick_health_check():
    """Run a quick health check of the application"""
    print("Quick Health Check Started...")
    
    try:
        from auto_test_runner import AutoTestRunner
        
        # Create test runner
        runner = AutoTestRunner()
        
        # Quick checks
        checks = [
            ("Module Import", lambda: __import__('main')),
            ("CustomTkinter", lambda: __import__('customtkinter')),
            ("Pandas", lambda: __import__('pandas')),
            ("OpenPyXL", lambda: __import__('openpyxl')),
        ]
        
        passed = 0
        for check_name, check_func in checks:
            try:
                check_func()
                print(f"✓ {check_name}")
                passed += 1
            except Exception as e:
                print(f"✗ {check_name}: {e}")
        
        total = len(checks)
        print(f"\nHealth Check: {passed}/{total} checks passed")
        
        if passed == total:
            print("✓ Application is healthy!")
            return True
        else:
            print("⚠ Some issues detected")
            return False
            
    except Exception as e:
        print(f"Health check failed: {e}")
        return False

if __name__ == "__main__":
    success = main()
    sys.exit(0 if success else 1)
