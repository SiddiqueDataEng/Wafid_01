# WAFID - Medical Status Checker

An automated tool to check medical examination status from WAFID (Workers Accommodation Fund for Immigrant Doctors) and extract data into formatted Excel reports.

## Overview

WAFID is a Python-based automation tool that:
- Searches medical examination records by passport number
- Extracts medical status information (Name, Medical Center, Exam Date, Status)
- Downloads PDF certificates when available
- Generates organized Excel reports with timestamps
- Processes multiple records in batch

## Features

✅ **Batch Processing** - Process multiple passport numbers from an Excel file  
✅ **Automated Web Scraping** - Uses Selenium for reliable data extraction  
✅ **PDF Downloads** - Automatically downloads medical certificates  
✅ **Excel Export** - Generates formatted reports with styling and borders  
✅ **Error Handling** - Graceful handling of missing records and network issues  
✅ **Timestamp Tracking** - All outputs include date/time stamps  
✅ **Virtual Environment** - Isolated Python environment setup  

## Requirements

- Python 3.7+
- Windows OS (batch files included)
- Internet connection
- Chrome browser (for Selenium WebDriver)

### Dependencies

```
pandas
selenium
webdriver-manager
openpyxl
```

## Installation & Setup

### Quick Start (Windows)

1. **Clone or download this repository**

2. **Run the startup script:**
   ```bash
   start.bat
   ```
   This will automatically:
   - Create a Python virtual environment
   - Install all required dependencies
   - Run the application

### Manual Setup

1. **Create virtual environment:**
   ```bash
   python -m venv venv
   ```

2. **Activate virtual environment:**
   ```bash
   .\venv\Scripts\Activate.ps1
   ```

3. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

4. **Run the application:**
   ```bash
   python Wafid_OutPut.py
   ```

## Usage

### Input File Format

Create an Excel file with passport numbers. The tool accepts these column names:
- `Passport No`
- `Passport`
- `Passport#`
- `PP#`
- `PP`
- `PPNo`
- `Passport Number`

**Example:**
| Passport No |
|-------------|
| AB1234567   |
| CD9876543   |

### Running the Tool

1. Execute `start.bat` or run `python Wafid_OutPut.py`
2. Select your Excel file when prompted
3. The tool will:
   - Search each passport number on WAFID website
   - Extract medical status information
   - Download available PDFs
   - Generate an Excel report

### Output

Results are saved to: `C:\Users\[YourUsername]\Downloads\Medical_Status_[TIMESTAMP]\`

**Output Excel file includes:**
- Sr# (Serial Number)
- Passport No
- Name
- Medical Center
- Medical Exam Date
- Status (Fit/Unfit/No Record)
- Associated PDF files

## File Structure

```
Wafid/
├── start.bat              # Main entry point (Windows)
├── wafid.ps1              # PowerShell setup script
├── Wafid_OutPut.py        # Main application logic
├── Wafid_Input.py         # Input handling (template)
├── requirements.txt       # Python dependencies
├── github.bat             # Git upload utility
└── README.md              # This file
```

## How It Works

1. **Setup Phase** (`wafid.ps1`)
   - Creates isolated Python virtual environment
   - Installs all required packages
   - Verifies dependencies

2. **Execution Phase** (`Wafid_OutPut.py`)
   - Prompts user to select Excel file
   - Initializes Chrome WebDriver with download preferences
   - Iterates through each passport number
   - Navigates to WAFID medical status search
   - Extracts data from form fields
   - Downloads PDFs when available
   - Compiles results into formatted Excel report

3. **Output Phase**
   - Saves Excel with professional formatting
   - Auto-adjusts column widths
   - Adds borders and styling
   - Opens output folder automatically

## Troubleshooting

### "No file selected" error
- Make sure to select an Excel file when prompted
- File must be in `.xlsx` or `.xls` format

### Chrome WebDriver issues
- `webdriver-manager` automatically downloads the correct Chrome driver
- Ensure Chrome browser is installed
- Check internet connection

### "No valid column for Passport Number detected"
- Verify your Excel file has a column with one of these names:
  - Passport No, Passport, Passport#, PP#, PP, PPNo, Passport Number

### Virtual environment activation fails
- Run PowerShell as Administrator
- Check execution policy: `Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser`

### Selenium timeout errors
- Check internet connection
- WAFID website may be temporarily unavailable
- Increase wait times in code if needed

## Configuration

### Change Download Location

Edit `Wafid_OutPut.py` line:
```python
base_folder = os.path.join(os.path.expanduser("~"), "Downloads")  # Change to "Documents" if needed
```

### Adjust Wait Times

Modify WebDriver wait times (in seconds):
```python
WebDriverWait(driver, 4)  # Increase if pages load slowly
```

## Security Notes

- ⚠️ `github.bat` contains a GitHub token - **Do not commit this to public repositories**
- Keep your Excel input files secure as they contain passport information
- Output files contain personal medical information - handle appropriately

## Support & Issues

For issues or questions:
1. Check the troubleshooting section above
2. Review error messages in console output
3. Check `install_log.txt` for dependency issues
4. Verify WAFID website is accessible

## License

This project is provided as-is for authorized use only.

## Author

Muhammad Siddique  
Email: siddique.dea@gmail.com

---

**Last Updated:** February 2026  
**Version:** 1.1
