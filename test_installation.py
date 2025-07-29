#!/usr/bin/env python3
"""
Test script to verify that all required dependencies are properly installed
for the Excel File Comparator application.
"""

def test_imports():
    """Test if all required modules can be imported."""
    print("Testing imports...")
    
    try:
        import tkinter as tk
        print("✅ tkinter - OK")
    except ImportError as e:
        print(f"❌ tkinter - FAILED: {e}")
        return False
    
    try:
        import pandas as pd
        print("✅ pandas - OK")
    except ImportError as e:
        print(f"❌ pandas - FAILED: {e}")
        return False
    
    try:
        import openpyxl
        print("✅ openpyxl - OK")
    except ImportError as e:
        print(f"❌ openpyxl - FAILED: {e}")
        return False
    
    try:
        from typing import List, Dict, Tuple
        print("✅ typing - OK")
    except ImportError as e:
        print(f"❌ typing - FAILED: {e}")
        return False
    
    try:
        import threading
        print("✅ threading - OK")
    except ImportError as e:
        print(f"❌ threading - FAILED: {e}")
        return False
    
    return True

def test_pandas_excel():
    """Test if pandas can read Excel files."""
    print("\nTesting Excel file reading capability...")
    
    try:
        import pandas as pd
        import tempfile
        import os
        
        # Create a simple test Excel file
        test_data = {
            'Column1': ['A1', 'A2', 'A3'],
            'Column2': ['B1', 'B2', 'B3'],
            'Column3': ['C1', 'C2', 'C3']
        }
        df = pd.DataFrame(test_data)
        
        # Save to temporary file
        with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
            df.to_excel(tmp.name, index=False)
            tmp_filename = tmp.name
        
        # Try to read it back
        df_read = pd.read_excel(tmp_filename)
        
        # Clean up
        os.unlink(tmp_filename)
        
        print("✅ Excel read/write - OK")
        return True
        
    except Exception as e:
        print(f"❌ Excel read/write - FAILED: {e}")
        return False

def test_gui():
    """Test if GUI can be created."""
    print("\nTesting GUI creation...")
    
    try:
        import tkinter as tk
        from tkinter import ttk
        
        # Create a minimal window
        root = tk.Tk()
        root.withdraw()  # Hide the window
        
        # Test basic widgets
        frame = ttk.Frame(root)
        label = ttk.Label(frame, text="Test")
        button = ttk.Button(frame, text="Test")
        
        root.destroy()
        print("✅ GUI creation - OK")
        return True
        
    except Exception as e:
        print(f"❌ GUI creation - FAILED: {e}")
        return False

def main():
    """Run all tests."""
    print("Excel File Comparator - Installation Test")
    print("=" * 50)
    
    all_passed = True
    
    # Test imports
    if not test_imports():
        all_passed = False
    
    # Test Excel functionality
    if not test_pandas_excel():
        all_passed = False
    
    # Test GUI
    if not test_gui():
        all_passed = False
    
    print("\n" + "=" * 50)
    if all_passed:
        print("🎉 All tests passed! Your installation is ready.")
        print("You can now run: python excel_compare.py")
    else:
        print("❌ Some tests failed. Please check the errors above.")
        print("Try running: pip install -r requirements.txt")
    
    print("\nPress Enter to exit...")
    input()

if __name__ == "__main__":
    main() 