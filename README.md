# Schedule PL Generator

This application processes Excel files containing Stock Details and Trial Balance data to automatically generate an exact replica of the Schedule PL (Profit & Loss) sheet with proper styling and formatting.

## Features

- **Exact Schedule PL Replica**: Creates a perfect copy of the original Schedule PL structure
- **Proper Styling**: Maintains exact fonts, alignment, and formatting from the original
- **Formula Integration**: Uses VLOOKUP formulas to pull data from source sheets (as per logic.txt)
- **Empty Cell Preservation**: Keeps all non-formula cells empty with proper styling
- **Web Interface**: User-friendly Streamlit web application for file upload and processing
- **Command Line Tool**: Standalone Python script for batch processing
- **Excel Compatibility**: Works with .xlsx and .xls files

## Requirements

- Python 3.7+
- Required packages (install via `pip install -r requirements.txt`):
  - streamlit
  - openpyxl
  - pandas

## Installation

1. Clone or download this repository
2. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```

## Usage

### Method 1: Web Application (Recommended)

1. Run the Streamlit application:
   ```bash
   streamlit run schedule_pl_streamlit.py
   ```

2. Open your browser and go to `http://localhost:8501`

3. Upload an Excel file containing:
   - `Stock Details` worksheet
   - `TB as on 31.03.2025` worksheet

4. Click "Generate Schedule PL" to process the file

5. Download the updated Excel file with the new Schedule PL sheet

### Method 2: Command Line

1. Run the standalone script:
   ```bash
   python schedule_pl_standalone.py <path_to_excel_file>
   ```

   Example:
   ```bash
   python schedule_pl_standalone.py Working.xlsx
   ```

2. The script will create a new file with `_schedule_pl` suffix

## Input File Requirements

Your Excel file must contain these worksheets:

### Stock Details Sheet
- Contains material consumption data
- Items in column B (rows 5-17)
- Closing values in column R (column 18)

### TB as on 31.03.2025 Sheet
- Contains trial balance data
- Account names in column B
- Amounts in columns D and F

## Generated Schedule PL Structure

The generated Schedule PL is an **exact replica** of the original with:

### **Exact Structure (123 rows, 2 columns)**
- **Same row and column layout** as the original
- **Identical fonts and styling** (Arial 10 italic, Arial 10 bold italic, Calibri 11, etc.)
- **Same alignment** (left-center, center-center)
- **Proper column widths** (40 for column A, 20 for column B)

### **Formula Cells (as per logic.txt)**
Only the following cells contain formulas, all others are left empty:

1. **Stock Items (Rows 5-17)**: VLOOKUP from Stock Details
2. **Trading Sale (Row 18)**: VLOOKUP from TB
3. **Sum Formulas**: B20, B34, B38, B40, B61, B62, B112
4. **Hire Charges**: Rows 26, 29, 30, 31, 32, 33
5. **Operating Expenses**: Rows 44, 45, 46, 47, 48, 49, 50
6. **Administrative**: Rows 56, 57
7. **General Expenses**: Rows 93, 94, 95, 96, 98, 99, 100, 101, 102, 103, 104, 105, 106, 107, 108, 109, 111

### **Empty Cells with Proper Styling**
All non-formula cells are left empty but maintain the exact same:
- Font family, size, bold, and italic properties
- Text alignment
- Cell formatting

## Formula Logic

The application uses VLOOKUP formulas to pull data from the source sheets:

- **Stock Details**: `=VLOOKUP($A5,'Stock Details'!$B$5:$R$17,17,FALSE)`
- **TB Sheet**: `=VLOOKUP("ACCOUNT_NAME",'TB as on 31.03.2025'!B5:F194,4,FALSE)`

## Files

### **Main Applications (Recommended)**
- `schedule_pl_streamlit.py` - **Streamlit web application** with exact formulas from Working.xlsx
- `schedule_pl_standalone.py` - **Standalone command-line script** with exact formulas from Working.xlsx

### **Alternative Applications**
- `exact_schedule_pl_generator.py` - Streamlit web application for exact replica
- `exact_process_excel.py` - Standalone command-line script for exact replica
- `schedule_pl_generator.py` - Original Streamlit web application (simplified version)
- `process_excel.py` - Original standalone command-line script (simplified version)

### **Supporting Files**
- `requirements.txt` - Python dependencies
- `random_gen.py` - Random data generator for Stock Details (bonus tool)
- `logic.txt` - Original formula logic reference

## Troubleshooting

### Common Issues

1. **Missing Worksheets**: Ensure your Excel file contains both required worksheets
2. **Permission Errors**: Close the Excel file before processing
3. **Formula Errors**: Check that account names in TB sheet match the expected names

### Error Messages

- `Missing required sheets`: Your Excel file doesn't contain the required worksheets
- `Permission denied`: The Excel file is open in another application
- `Error processing file`: Check the file format and structure

## Support

For issues or questions, please check:
1. File format (must be .xlsx or .xls)
2. Worksheet names (exact match required)
3. Data structure in source sheets

## License

This project is provided as-is for educational and business use.
