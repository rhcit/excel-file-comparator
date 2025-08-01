# 📊 Excel File Comparator - Missing Data Detector

[![Python](https://img.shields.io/badge/Python-3.7+-blue.svg)](https://www.python.org/downloads/)
[![License](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Platform](https://img.shields.io/badge/Platform-Windows-lightgrey.svg)](https://www.microsoft.com/windows)
[![GUI](https://img.shields.io/badge/GUI-Tkinter-orange.svg)](https://docs.python.org/3/library/tkinter.html)

A modern, feature-rich Python application for comparing Excel files and detecting missing data across multiple files. Built with a beautiful GUI using Tkinter, this tool helps you identify discrepancies in your data with ease.

## ✨ Features

- **🔍 Missing Data Detection**: Find records present in one file but missing in others
- **📁 Flexible File Support**: Compare 2 or 3 Excel files simultaneously
- **⚙️ File-Specific Settings**: Specify different key columns and starting rows for each file
- **💾 Settings Persistence**: Remember your last used settings automatically
- **📊 Modern GUI**: Beautiful, responsive interface with modern styling
- **🔧 Excel Compatibility**: Support for both `.xls` and `.xlsx` file formats
- **📤 Export Results**: Save comparison results to text files
- **🚀 Standalone Executable**: Available as a Windows `.exe` file

## 🚀 Quick Start

### Option 1: Run from Source

1. **Clone the repository**:
   ```bash
   git clone https://github.com/yourusername/excel-file-comparator.git
   cd excel-file-comparator
   ```

2. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

3. **Run the application**:
   ```bash
   python excel_compare.py
   ```

### Option 2: Use the Executable

Download the latest release and run `ExcelComparator.exe` directly - no Python installation required!

## 📋 Requirements

- Python 3.7 or higher
- Windows OS (for executable version)
- Required Python packages (see `requirements.txt`):
  - pandas >= 1.5.0
  - openpyxl >= 3.0.0
  - xlrd >= 2.0.0
  - xlwt >= 1.3.0

## 🎯 How to Use

### 1. Select Files
- Choose 2 or 3 Excel files to compare
- Support for both `.xls` and `.xlsx` formats

### 2. Configure Settings
- **Key Columns**: Specify which column contains unique identifiers for each file
  - Example: File 1 uses Column A, File 2 uses Column C, File 3 uses Column E
- **Starting Rows**: Define where data begins in each file (skip headers/empty rows)
- **Comparison Mode**: Choose between 2-file or 3-file comparison

### 3. Find Missing Data
- Click "Find Missing Data" to start the comparison
- Results show records missing from each file
- Export results to a text file if needed

### 4. Save Settings
- Enable auto-save to remember your configuration
- Manually save/load settings as needed

## 📁 Project Structure

```
excel-file-comparator/
├── excel_compare.py              # Main application
├── requirements.txt              # Python dependencies
├── README.md                     # This file
├── QUICK_START.md               # Quick start guide
├── EXECUTABLE_SUMMARY.md        # Executable information
├── EXCEL_FILE_TROUBLESHOOTING.md # Troubleshooting guide
├── create_sample_files.py       # Generate test files
├── test_installation.py         # Verify installation
├── build_exe.py                 # Build executable
├── build_exe_simple.py          # GUI build tool
├── build_exe.bat                # Batch build script
├── run.bat                      # Run application
└── run_exe.bat                  # Run executable
```

## 🔧 Building the Executable

### Method 1: Using build_exe.py
```bash
python build_exe.py
```

### Method 2: Using auto-py-to-exe GUI
```bash
python build_exe_simple.py
```

### Method 3: Direct PyInstaller
```bash
pyinstaller --onefile --windowed --name ExcelComparator excel_compare.py
```

## 📊 Example Usage

### Scenario: Inventory Reconciliation
You have three inventory files:
- **File 1**: Current inventory (Column A = Product ID, starts at row 3)
- **File 2**: Warehouse inventory (Column C = Product ID, starts at row 2)  
- **File 3**: Supplier inventory (Column E = Product ID, starts at row 2)

**Settings**:
- File 1: Key Column = A, Start Row = 3
- File 2: Key Column = C, Start Row = 2
- File 3: Key Column = E, Start Row = 2

**Result**: The tool will identify products missing from each inventory file, helping you reconcile discrepancies.

## 🛠️ Troubleshooting

### Common Issues

1. **Excel File Reading Errors**:
   - Ensure files aren't password-protected
   - Check file permissions
   - Try saving as `.xlsx` format

2. **Missing Dependencies**:
   - Run `python test_installation.py` to verify setup
   - Reinstall requirements: `pip install -r requirements.txt`

3. **Build Issues**:
   - Ensure PyInstaller is installed: `pip install pyinstaller`
   - Check Windows Defender isn't blocking the build

For detailed troubleshooting, see [EXCEL_FILE_TROUBLESHOOTING.md](EXCEL_FILE_TROUBLESHOOTING.md).

## 🤝 Contributing

1. Fork the repository
2. Create a feature branch (`git checkout -b feature/amazing-feature`)
3. Commit your changes (`git commit -m 'Add amazing feature'`)
4. Push to the branch (`git push origin feature/amazing-feature`)
5. Open a Pull Request

## 📝 License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## 🙏 Acknowledgments

- Built with Python and Tkinter
- Excel file handling powered by pandas, openpyxl, and xlrd
- Executable packaging with PyInstaller

## 📞 Support

If you encounter any issues or have questions:
1. Check the troubleshooting guide
2. Review the quick start documentation
3. Open an issue on GitHub

---

**Made with ❤️ for data professionals who need reliable Excel comparison tools** 