# Excel File Comparator - Missing Data Detector

A Python application to compare 2 or 3 Excel files and find missing data based on specified key columns. The tool identifies records that exist in some files but are missing in others, making it perfect for data reconciliation and quality checks.

## 🚀 Quick Start

### Option 1: Run the Executable (Recommended)
1. **Download the executable**: `dist/ExcelComparator.exe` (151 MB)
2. **Run directly**: Double-click `ExcelComparator.exe` or use `run_exe.bat`
3. **No Python installation required** - the executable is self-contained

### Option 2: Run with Python
1. **Install dependencies**: `pip install -r requirements.txt`
2. **Run the application**: `python excel_compare.py`
3. **Or use the batch file**: `run.bat`

## 📋 Features

- **Flexible File Comparison**: Compare 2 files or 3 files with a simple mode toggle
- **File-Specific Key Columns**: Specify different columns for each file (e.g., File 1: column A, File 2: column C, File 3: column E)
- **File-Specific Starting Rows**: Set different starting rows for each file to handle varying header structures
- **Missing Data Detection**: Find records that exist in some files but are missing in others
- **User-Friendly GUI**: Simple interface with file browsers and clear instructions
- **Export Results**: Save comparison results to text files
- **Standalone Executable**: No Python installation required on target machines
- **Settings Memory**: Automatically remembers your last used settings (file paths, key columns, starting rows)
- **Enhanced Excel Support**: Better handling of .xls and .xlsx files with multiple engines

## 🎯 Use Cases

### 2-File Comparison
- **Inventory vs. Sales**: Compare product lists between inventory and sales systems
- **Customer Database Sync**: Check customer records between two databases
- **Data Migration**: Verify data integrity during system migrations
- **Quality Control**: Compare production data with reference data

### 3-File Comparison
- **Serial Number Comparison**: Compare serial numbers across different files where they appear in different column positions:
  - **File 1**: Serial numbers in column A (1st column)
  - **File 2**: Serial numbers in column C (3rd column)  
  - **File 3**: Serial numbers in column E (5th column)

### Data Reconciliation
- Inventory vs. Sales vs. Purchase records
- Customer databases from different systems
- Product catalogs with different structures
- Financial data across multiple sources

## 📖 How to Use

### 1. Select Comparison Mode
- **Compare 2 Files**: For simple two-file comparisons
- **Compare 3 Files**: For comprehensive three-file analysis
- The interface automatically adjusts to show/hide the third file section

### 2. Select Files
- Click "Browse" to select Excel files (.xlsx or .xls)
- Files can have different structures and column layouts
- Only the required number of files will be shown based on your mode selection

### 3. Configure Key Columns
- **File 1 Key Column**: Enter the column containing your key data (e.g., "A" for column 1)
- **File 2 Key Column**: Enter the column containing your key data (e.g., "C" for column 3)
- **File 3 Key Column**: Enter the column containing your key data (e.g., "E" for column 5) - only shown in 3-file mode

### 4. Set Starting Rows
- **File 1 Starting Row**: Row where data begins (e.g., "3" if headers are in rows 1-2)
- **File 2 Starting Row**: Row where data begins (e.g., "2" if header is in row 1)
- **File 3 Starting Row**: Row where data begins (e.g., "2" if header is in row 1) - only shown in 3-file mode

### 5. Find Missing Data
- Click "Find Missing Data" to start the comparison
- Results show which records are missing from each file

## 💾 Settings Memory Feature

The application now includes a powerful settings memory feature that saves you time:

### Automatic Settings Saving
- **Auto-save enabled by default**: Your settings are automatically saved when you:
  - Change comparison mode (2 or 3 files)
  - Select files
  - Change key columns or starting rows
  - Run comparisons
- **Settings file**: `excel_comparator_settings.json` (created automatically)

### Manual Settings Control
- **💾 Save Settings**: Manually save current settings
- **📂 Load Settings**: Restore previously saved settings
- **🗑️ Clear Settings**: Reset all settings to defaults
- **Auto-save checkbox**: Enable/disable automatic saving

### What Gets Remembered
- **Comparison mode**: 2 files or 3 files
- **File paths**: All Excel file locations
- **Key columns**: Column specifications for each file
- **Starting rows**: Row numbers for each file
- **Auto-save preference**: Whether to auto-save settings

### Benefits
- **No re-entry needed**: Settings are automatically loaded when you start the application
- **Consistent workflow**: Perfect for repeated comparisons with the same files
- **Multiple configurations**: Save different settings for different projects
- **Time saving**: No need to re-enter file paths and column settings each time

## 📁 File Structure

```
CompareTools/
├── excel_compare.py                    # Main Python application
├── requirements.txt                    # Python dependencies
├── README.md                          # This documentation
├── EXCEL_FILE_TROUBLESHOOTING.md      # Excel file troubleshooting guide
├── QUICK_START.md                     # Quick start guide
├── run.bat                            # Python launcher
├── run_exe.bat                        # Executable launcher
├── build_exe.py                       # Executable builder script
├── build_exe_simple.py                # Simple executable builder
├── build_exe.bat                      # Windows batch builder
├── create_sample_files.py             # Sample file generator
├── test_installation.py               # Installation tester
├── excel_comparator_settings.json     # Settings file (auto-created)
├── dist/
│   └── ExcelComparator.exe            # Standalone executable (151 MB)
├── build/                             # Build files (can be deleted)
└── sample files (optional)
```

## 🔧 Building the Executable

### Automated Build
```bash
# Option 1: Python script
python build_exe.py

# Option 2: Windows batch file
build_exe.bat

# Option 3: Simple GUI builder
python build_exe_simple.py
```

### Manual Build
```bash
# Install PyInstaller
pip install pyinstaller

# Build executable
pyinstaller --onefile --windowed --name=ExcelComparator excel_compare.py
```

### Build Requirements
- Python 3.7+
- PyInstaller
- All dependencies from requirements.txt

## 📊 Example Output

### 2-File Comparison
```
📊 MISSING DATA SUMMARY (2 FILES)
==================================================
File 1: 5 records, 2 missing
File 2: 4 records, 3 missing

❌ Found 5 missing records across all files:

=== MISSING IN FILE 1 (inventory.xlsx) ===
Records that exist in other files but are missing in this file:
1. P006
2. P007

=== MISSING IN FILE 2 (sales.xlsx) ===
Records that exist in other files but are missing in this file:
1. P003
2. P005
3. P008
```

### 3-File Comparison
```
📊 MISSING DATA SUMMARY (3 FILES)
==================================================
File 1: 5 records, 2 missing
File 2: 4 records, 3 missing  
File 3: 4 records, 3 missing

❌ Found 8 missing records across all files:

=== MISSING IN FILE 1 (sample_file1.xlsx) ===
Records that exist in other files but are missing in this file:
1. 12350
2. 12351

=== MISSING IN FILE 2 (sample_file2.xlsx) ===
Records that exist in other files but are missing in this file:
1. 12347
2. 12349
3. 12351
```

## 🧪 Testing

### Create Sample Files
```bash
python create_sample_files.py
```

### Test Installation
```bash
python test_installation.py
```

### Sample Test Scenarios

#### 2-File Test
1. Run `python create_sample_files.py` to create test files
2. Open `ExcelComparator.exe` or run `python excel_compare.py`
3. Select "Compare 2 Files" mode
4. Select `sample_file1.xlsx` and `sample_file2.xlsx`
5. Set key columns: File 1=A, File 2=C
6. Set starting rows: File 1=3, File 2=2
7. Click "Find Missing Data"

#### 3-File Test
1. Run `python create_sample_files.py` to create test files
2. Open `ExcelComparator.exe` or run `python excel_compare.py`
3. Select "Compare 3 Files" mode
4. Select all 3 sample files
5. Set key columns: File 1=A, File 2=C, File 3=E
6. Set starting rows: File 1=3, File 2=2, File 3=2
7. Click "Find Missing Data"
8. **Settings will be automatically saved** - next time you open the app, everything will be pre-filled!

## 🔍 Troubleshooting

### Common Issues

**"Python is not recognized"**
- Install Python and add it to PATH
- Or use the executable version

**"Module not found" errors**
- Run `pip install -r requirements.txt`
- Or use the executable version

**"File not found" errors**
- Ensure Excel files exist and are accessible
- Check file paths and permissions

**Build errors**
- Ensure PyInstaller is installed: `pip install pyinstaller`
- Check that all dependencies are installed
- Try the simple build script: `python build_exe_simple.py`

**Settings not saving/loading**
- Check file permissions in the application directory
- Ensure the `excel_comparator_settings.json` file is not read-only
- Try manually saving settings using the "Save Settings" button

**Mode switching issues**
- The interface automatically adjusts when you change between 2-file and 3-file modes
- File 3 settings are preserved when switching back to 3-file mode
- Clear settings if you encounter any display issues

### Excel File Issues

**xlrd errors with .xls files**
- **Most common issue**: File has .xls extension but is in newer Excel format
- **Solution**: Convert file to .xlsx format in Excel
- **Alternative**: Save as "Excel 97-2003 Workbook (.xls)" in Excel
- **See detailed guide**: `EXCEL_FILE_TROUBLESHOOTING.md`

**File format recommendations**
- **Best**: Use .xlsx format whenever possible
- **Legacy**: Only use .xls if absolutely necessary
- **Conversion**: Open in Excel and save as .xlsx

**Enhanced error handling**
- The application now provides specific error messages for Excel file issues
- Multiple engine support (openpyxl, xlrd) for better compatibility
- Detailed troubleshooting guidance in error messages

### Performance Tips
- For large files (>10,000 rows), the comparison may take several seconds
- The executable version may start slower but runs independently
- Close other applications to free up memory
- Settings memory feature works with both Python and executable versions
- 2-file comparisons are faster than 3-file comparisons

## 📝 Technical Details

### Supported File Formats
- Excel files (.xlsx, .xls)
- Files with different column structures
- Files with varying numbers of header rows

### Excel Reading Engines
- **openpyxl**: Primary engine for .xlsx files
- **xlrd**: Fallback engine for .xls files
- **Multiple engine support**: Automatic fallback for better compatibility

### Key Column Specification
- **Letter format**: A, B, C, D, E, F, G, H, I, J, K, L, M, N, O, P, Q, R, S, T, U, V, W, X, Y, Z, AA, AB, etc.
- **Number format**: 1, 2, 3, 4, 5, etc. (1-based indexing)

### Comparison Logic
- Extracts key values from specified columns in each file
- Creates sets of unique records for comparison
- Identifies records present in other files but missing in each file
- Handles empty cells and different data types
- Works with 2 or 3 files dynamically

### Settings Storage
- **Format**: JSON file (`excel_comparator_settings.json`)
- **Location**: Same directory as the application
- **Content**: Comparison mode, file paths, key columns, starting rows, auto-save preference
- **Auto-load**: Settings are automatically loaded when the application starts

## 🤝 Contributing

Feel free to submit issues, feature requests, or pull requests to improve the application.

## 📄 License

This project is open source and available under the MIT License.

---

**Note**: The executable version (151 MB) includes all dependencies and Python runtime, making it completely self-contained and portable across Windows systems. The settings memory feature works with both the Python and executable versions, and supports both 2-file and 3-file comparison modes. Enhanced Excel file support provides better compatibility with various file formats and clearer error messages for troubleshooting. 