#!/usr/bin/env python3
"""
Script to create sample Excel files for testing the Excel File Comparator.
This creates 3 Excel files with serial numbers in different column positions.
"""

import pandas as pd
import os

def create_sample_files():
    """Create 3 sample Excel files with serial numbers in different columns."""
    
    # File 1: Serial numbers in column 1 (A)
    file1_data = {
        'Serial_Number': ['12345', '12346', '12347', '12348', '12349'],
        'Product_Name': ['Laptop', 'Mouse', 'Keyboard', 'Monitor', 'Headphones'],
        'Price': [999.99, 25.50, 75.00, 299.99, 89.99],
        'Category': ['Electronics', 'Accessories', 'Accessories', 'Electronics', 'Accessories']
    }
    
    # Add empty rows at the beginning
    df1 = pd.DataFrame(file1_data)
    empty_rows = pd.DataFrame([['', '', '', ''] for _ in range(2)], columns=df1.columns)
    df1_with_header = pd.concat([empty_rows, df1], ignore_index=True)
    df1_with_header.to_excel('sample_file1.xlsx', index=False)
    print("✅ Created sample_file1.xlsx - Serial numbers in column 1 (A)")
    print("   Contains serials: 12345, 12346, 12347, 12348, 12349")
    
    # File 2: Serial numbers in column 3 (C)
    file2_data = {
        'Product_Name': ['Laptop', 'Mouse', 'Monitor', 'Webcam'],
        'Price': [999.99, 29.99, 299.99, 45.00],
        'Serial_Number': ['12345', '12346', '12348', '12350'],
        'Stock_Level': [50, 100, 30, 25],
        'Department': ['Electronics', 'Accessories', 'Electronics', 'Accessories']
    }
    
    # Add empty row at the beginning
    df2 = pd.DataFrame(file2_data)
    empty_row = pd.DataFrame([['', '', '', '', '']], columns=df2.columns)
    df2_with_header = pd.concat([empty_row, df2], ignore_index=True)
    df2_with_header.to_excel('sample_file2.xlsx', index=False)
    print("✅ Created sample_file2.xlsx - Serial numbers in column 3 (C)")
    print("   Contains serials: 12345, 12346, 12348, 12350 (missing 12347, 12349)")
    
    # File 3: Serial numbers in column 5 (E)
    file3_data = {
        'Product_Name': ['Laptop', 'Keyboard', 'Headphones', 'Microphone'],
        'Price': [1099.99, 75.00, 89.99, 35.00],
        'Category': ['Electronics', 'Accessories', 'Accessories', 'Accessories'],
        'Stock': [50, 75, 45, 40],
        'Serial_Number': ['12345', '12347', '12349', '12351']
    }
    df3 = pd.DataFrame(file3_data)
    df3.to_excel('sample_file3.xlsx', index=False)
    print("✅ Created sample_file3.xlsx - Serial numbers in column 5 (E)")
    print("   Contains serials: 12345, 12347, 12349, 12351 (missing 12346, 12348)")
    
    print("\n📋 Sample files created successfully!")
    print("\nTo test the Missing Data Detector:")
    print("1. Run: python excel_compare.py")
    print("2. Select the 3 sample files:")
    print("   - sample_file1.xlsx")
    print("   - sample_file2.xlsx") 
    print("   - sample_file3.xlsx")
    print("3. Set key columns and starting rows:")
    print("   - File 1: Key Column A (Serial numbers in column 1), Starting Row 3")
    print("   - File 2: Key Column C (Serial numbers in column 3), Starting Row 2")
    print("   - File 3: Key Column E (Serial numbers in column 5), Starting Row 2")
    print("4. Click 'Find Missing Data'")
    print("\nExpected missing data:")
    print("- File 1 missing: 12350, 12351 (exist in other files)")
    print("- File 2 missing: 12347, 12349, 12351 (exist in other files)")
    print("- File 3 missing: 12346, 12348, 12350 (exist in other files)")

if __name__ == "__main__":
    create_sample_files() 