#!/usr/bin/env python3
"""
Build script to convert the Excel File Comparator to an executable (.exe) file.
This script uses PyInstaller to create a standalone executable.
"""

import os
import subprocess
import sys

def install_pyinstaller():
    """Install PyInstaller if not already installed."""
    try:
        import PyInstaller
        print("✅ PyInstaller is already installed")
    except ImportError:
        print("📦 Installing PyInstaller...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller"])
        print("✅ PyInstaller installed successfully")

def build_executable():
    """Build the executable using PyInstaller."""
    print("🔨 Building executable...")
    
    # PyInstaller command with options
    cmd = [
        "pyinstaller",
        "--onefile",                    # Create a single executable file
        "--windowed",                   # Don't show console window when running
        "--name=ExcelComparator",       # Name of the executable
        "--icon=icon.ico",              # Icon file (if exists)
        "--add-data=README.md;.",       # Include README in the executable
        "--add-data=QUICK_START.md;.",  # Include quick start guide
        "excel_compare.py"              # Main script to convert
    ]
    
    # Remove icon option if icon file doesn't exist
    if not os.path.exists("icon.ico"):
        cmd = [arg for arg in cmd if not arg.startswith("--icon")]
        print("⚠️  No icon.ico found, building without custom icon")
    
    try:
        subprocess.check_call(cmd)
        print("✅ Executable built successfully!")
        print(f"📁 Executable location: dist/ExcelComparator.exe")
        
        # Check if executable was created
        exe_path = "dist/ExcelComparator.exe"
        if os.path.exists(exe_path):
            file_size = os.path.getsize(exe_path) / (1024 * 1024)  # Size in MB
            print(f"📊 Executable size: {file_size:.1f} MB")
        else:
            print("❌ Executable not found in dist folder")
            
    except subprocess.CalledProcessError as e:
        print(f"❌ Error building executable: {e}")
        return False
    
    return True

def create_batch_file():
    """Create a batch file to run the executable."""
    batch_content = """@echo off
echo Starting Excel File Comparator...
echo.
if exist "dist\\ExcelComparator.exe" (
    start "" "dist\\ExcelComparator.exe"
) else (
    echo Error: ExcelComparator.exe not found in dist folder
    echo Please run build_exe.py first
    pause
)
"""
    
    with open("run_exe.bat", "w") as f:
        f.write(batch_content)
    
    print("✅ Created run_exe.bat for easy execution")

def main():
    """Main build process."""
    print("🚀 Excel File Comparator - Executable Builder")
    print("=" * 50)
    
    # Check if main script exists
    if not os.path.exists("excel_compare.py"):
        print("❌ Error: excel_compare.py not found")
        print("Please run this script from the project directory")
        return
    
    # Install PyInstaller
    install_pyinstaller()
    
    # Build executable
    if build_executable():
        # Create batch file
        create_batch_file()
        
        print("\n🎉 Build completed successfully!")
        print("\n📋 Next steps:")
        print("1. Run the executable: dist/ExcelComparator.exe")
        print("2. Or use the batch file: run_exe.bat")
        print("3. The executable is standalone and can be distributed")
        
        print("\n📁 Files created:")
        print("- dist/ExcelComparator.exe (main executable)")
        print("- run_exe.bat (launcher script)")
        print("- build/ (build files - can be deleted)")
        print("- ExcelComparator.spec (PyInstaller spec file)")
        
        print("\n💡 Tips:")
        print("- The executable is self-contained and doesn't need Python")
        print("- You can distribute the .exe file to other computers")
        print("- The executable will work on Windows systems")
        
    else:
        print("❌ Build failed. Please check the error messages above.")

if __name__ == "__main__":
    main() 