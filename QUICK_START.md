# Quick Start Guide - Excel Missing Data Detector

## 🚀 Get Started in 3 Steps

### Step 1: Install Dependencies
```bash
pip install pandas openpyxl
```

### Step 2: Create Sample Files (Optional)
```bash
python create_sample_files.py
```
This creates 3 test Excel files with intentionally missing records to demonstrate missing data detection.

### Step 3: Run the Application
```bash
python excel_compare.py
```

## 🎯 Quick Test with Sample Files

1. **Run the application**: `python excel_compare.py`
2. **Select files**: Browse and select `sample_file1.xlsx`, `sample_file2.xlsx`, `sample_file3.xlsx`
3. **Set key columns and starting rows**:
   - File 1: Key Column `A` (Product_ID), Starting Row `3`
   - File 2: Key Column `A` (Item_Code), Starting Row `2`
   - File 3: Key Column `A` (SKU), Starting Row `2`
4. **Click "Find Missing Data"**

## 📊 Expected Results

You should see missing data summary:
- **File 1**: 5 records, 2 missing (P006, P007)
- **File 2**: 4 records, 3 missing (P003, P005, P007)
- **File 3**: 4 records, 3 missing (P002, P004, P006)

## 🔧 Key Column Examples

| Scenario | File 1 | File 2 | File 3 | Purpose |
|----------|--------|--------|--------|---------|
| Single Key | Key Column `A` | Key Column `A` | Key Column `A` | Compare using single identifier |
| Composite Key | Key Columns `A,B` | Key Columns `A,B` | Key Columns `A,B` | Compare using multiple columns |
| Different Names | Key Column `A` | Key Column `A` | Key Column `A` | Compare equivalent columns with different names |

## 📁 Files in This Project

- `excel_compare.py` - Main application (Missing Data Detector)
- `create_sample_files.py` - Creates test files with missing records
- `test_installation.py` - Verifies installation
- `run.bat` - Windows batch file to run the app
- `requirements.txt` - Python dependencies
- `README.md` - Detailed documentation

## 🆘 Need Help?

- Run `python test_installation.py` to check if everything is working
- Check `README.md` for detailed instructions
- Make sure you have Python 3.7+ installed

## 💡 Key Features

- ✅ **Missing data detection** - Find records that exist in one file but are missing from others
- ✅ **File-specific key columns** - Each file can have different key column specifications
- ✅ **File-specific starting rows** - Each file can have different starting row positions
- ✅ **Flexible key formats** - Use Excel letters (A,B,C) or numbers (1,2,3)
- ✅ **Composite keys** - Use multiple columns as unique identifiers
- ✅ **Detailed results** - Shows summary statistics and specific missing records
- ✅ **Export capability** - Save results to text files 