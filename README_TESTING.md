# Automatic QA Testing System

## 🧪 Overview

This repository contains a comprehensive automatic QA testing and crash detection system for the Warehouse Management Application. The system automatically tests all functionality, detects crashes, and generates detailed reports.

## 📁 Files Created

### Core Testing Files

1. **`auto_test_runner.py`** - Main automatic testing framework
   - Basic functionality testing
   - Database operations testing
   - Dialog operations testing
   - Fuzz input testing
   - Error handling testing
   - Memory usage testing

2. **`test_runner_integration.py`** - Extended UI testing framework
   - UI interaction testing
   - Button click simulation
   - Text input simulation
   - Performance testing
   - Edge cases testing

3. **`run_tests.py`** - Main entry point for test execution
   - Interactive test selection
   - Health check functionality
   - Module dependency checking

4. **`README_TESTING.md`** - This documentation file

## 🚀 How to Run Tests

### Method 1: Interactive Test Runner

```bash
python run_tests.py
```

This will show an interactive menu:
```
Select test mode:
1. Basic Functionality Tests
2. Comprehensive UI Tests
3. Quick Health Check
```

### Method 2: Direct Test Execution

#### Basic Tests Only
```bash
python auto_test_runner.py
```

#### Comprehensive UI Tests
```bash
python test_runner_integration.py
```

#### Quick Health Check
```bash
python -c "from run_tests import run_quick_health_check; run_quick_health_check()"
```

### Method 3: From Within the Application

You can also run tests directly from the main application (if test modules are integrated):

```python
# In main.py or via Python console
app = WarehouseManager()
app.run_auto_tests()  # Basic tests
app.run_comprehensive_tests()  # Comprehensive tests
```

## 📊 Test Coverage

### Basic Functionality Tests ✅

- **Application Initialization**
  - CustomTkinter setup
  - Window creation
  - Database initialization

- **UI Components**
  - Widget creation (CTkFrame, CTkLabel, CTkButton, etc.)
  - Widget existence verification
  - Basic widget functionality

- **Database Operations**
  - Database file creation
  - Data loading
  - Filter operations
  - Data validation

- **Dialog Operations**
  - Add/Edit part dialog
  - Machines manager dialog
  - Alert window dialog
  - Dialog lifecycle testing

### Comprehensive UI Tests 🖱️

- **UI Interactions**
  - Button click simulation
  - Text input simulation
  - Combobox selection
  - Form field testing

- **Dialog Interactions**
  - Dialog opening/closing
  - Form field population
  - Button interactions in dialogs
  - Multi-dialog testing

- **Data Operations**
  - Filter application
  - Filter reset
  - Data loading performance
  - Data validation

- **Edge Cases**
  - Long string handling
  - Special character handling
  - Numeric boundaries
  - Empty/null values

- **Performance Testing**
  - Widget creation/destruction speed
  - Data loading performance
  - Memory usage monitoring
  - Response time measurement

### Fuzz Testing 🎲

- **Random String Generation**
  - Various lengths (5, 10, 50, 100 characters)
  - Empty strings
  - Numbers only
  - Special characters
  - Newlines and tabs

- **Boundary Testing**
  - Maximum input lengths
  - Numeric limits
  - Invalid data types
  - Null/empty values

## 📄 Output Files

### Log Files
- **`auto_test_report_YYYYMMDD_HHMMSS.log`** - Detailed test execution log
  - Timestamp for each test
  - Success/failure status
  - Error details and stack traces
  - Performance metrics

### HTML Report
- **`auto_test_report.html`** - Visual test report
  - Summary statistics
  - Test results by category
  - Crash details
  - Interactive visualization

## 🐛 Crash Detection

The system automatically detects and logs:

1. **Application Crashes**
   - Unhandled exceptions
   - Widget destruction errors
   - Threading issues

2. **Dialog Failures**
   - Dialog creation failures
   - Widget access errors
   - Modal dialog issues

3. **Data Operation Failures**
   - File access errors
   - Database connection issues
   - Data validation failures

4. **Memory Issues**
   - Memory leaks detection
   - Excessive memory usage
   - Widget cleanup failures

## 🔧 Configuration

### Test Parameters

You can modify test parameters in the test files:

```python
# In auto_test_runner.py
class AutoTestRunner:
    def __init__(self):
        # Adjust test parameters
        self.test_delay = 0.1  # Delay between UI actions
        self.max_test_items = 10  # Max items to test
        self.memory_threshold = 50  # MB memory increase threshold
```

### Custom Tests

Add custom tests by extending the test classes:

```python
class CustomTestRunner(AutoTestRunner):
    def test_custom_feature(self):
        """Test custom functionality"""
        try:
            # Your test logic here
            self.log_test_result("Custom Feature", "PASS", "Test passed")
            return True
        except Exception as e:
            self.log_test_result("Custom Feature", "FAIL", "Test failed", e)
            return False
```

## 📈 Performance Metrics

The system tracks:

- **Execution Time**: Time taken for each test
- **Memory Usage**: Before/after memory consumption
- **Widget Performance**: Creation/destruction speed
- **Data Loading**: Database operation speed
- **UI Responsiveness**: Button click response time

## 🚨 Error Handling

The test system includes comprehensive error handling:

1. **Graceful Failures**: Tests continue even if one fails
2. **Detailed Logging**: Complete error information captured
3. **Stack Traces**: Full debugging information
4. **Recovery**: System attempts to recover from errors
5. **Cleanup**: Proper resource cleanup on failure

## 🎯 Best Practices

1. **Run Tests Before Deployment**: Always run tests before releasing
2. **Check Reports**: Review both log and HTML reports
3. **Monitor Performance**: Keep an eye on performance metrics
4. **Fix Crashes**: Address all detected crashes promptly
5. **Update Tests**: Add new tests for new features

## 🔍 Troubleshooting

### Common Issues

1. **Module Import Errors**
   ```
   ImportError: No module named 'customtkinter'
   ```
   **Solution**: Install required packages:
   ```bash
   pip install customtkinter pandas openpyxl
   ```

2. **GUI Testing Issues**
   ```
   TclError: couldn't connect to display
   ```
   **Solution**: Run in environment with GUI support or use X11 forwarding

3. **Permission Errors**
   ```
   PermissionError: [Errno 13] Permission denied
   ```
   **Solution**: Ensure write permissions for log files

4. **Memory Issues**
   ```
   MemoryError: Unable to allocate array
   ```
   **Solution**: Reduce test scope or increase system memory

### Debug Mode

Enable debug mode by setting environment variable:
```bash
export DEBUG_TESTS=1
python run_tests.py
```

## 📞 Support

For issues with the testing system:

1. Check the log files for detailed error information
2. Review the HTML report for visual indicators
3. Ensure all dependencies are installed
4. Verify GUI environment is properly configured

## 🔄 Continuous Integration

You can integrate these tests into CI/CD pipelines:

```yaml
# Example GitHub Actions
- name: Run QA Tests
  run: |
    python run_tests.py
    # Upload test reports
    upload_artifact: auto_test_report.html
```

---

**Note**: This testing system is designed to be non-invasive and safe for production code testing. Tests are isolated and don't modify actual data unless specifically configured to do so.
