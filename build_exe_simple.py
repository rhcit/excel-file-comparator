#!/usr/bin/env python3
"""
Simple build script to convert the Excel File Comparator to an executable.
This script installs auto-py-to-exe and launches the GUI builder.
"""

import os
import subprocess
import sys
import webbrowser

def install_auto_py_to_exe():
    """Install auto-py-to-exe if not already installed."""
    try:
        import auto_py_to_exe
        print("✅ auto-py-to-exe is already installed")
        return True
    except ImportError:
        print("📦 Installing auto-py-to-exe...")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", "auto-py-to-exe"])
            print("✅ auto-py-to-exe installed successfully")
            return True
        except subprocess.CalledProcessError:
            print("❌ Failed to install auto-py-to-exe")
            return False

def launch_auto_py_to_exe():
    """Launch the auto-py-to-exe GUI."""
    print("🚀 Launching auto-py-to-exe GUI...")
    print("📋 Instructions:")
    print("1. In the GUI, click 'Browse' and select 'excel_compare.py'")
    print("2. Choose 'One File' and 'Window Based'")
    print("3. Set output directory to 'dist'")
    print("4. Click 'Convert .py to .exe'")
    print("5. Wait for the build to complete")
    
    try:
        subprocess.Popen([sys.executable, "-m", "auto_py_to_exe"])
        print("✅ auto-py-to-exe GUI launched successfully!")
    except Exception as e:
        print(f"❌ Error launching auto-py-to-exe: {e}")
        print("Try running manually: python -m auto_py_to_exe")

def create_manual_instructions():
    """Create manual build instructions."""
    instructions = """# Manual Build Instructions

## Option 1: Using auto-py-to-exe (Recommended)
1. Run: python build_exe_simple.py
2. Follow the GUI instructions

## Option 2: Using PyInstaller directly
1. Install PyInstaller: pip install pyinstaller
2. Run: pyinstaller --onefile --windowed --name=ExcelComparator excel_compare.py
3. Find the executable in: dist/ExcelComparator.exe

## Option 3: Using build_exe.py
1. Run: python build_exe.py
2. Follow the automated build process

## Requirements for the executable:
- Windows operating system
- No Python installation required on target machine
- The executable is self-contained

## File structure after build:
```
dist/
├── ExcelComparator.exe    # Main executable
└── (other files)

build/                     # Build files (can be deleted)
ExcelComparator.spec      # PyInstaller spec file
```

## Troubleshooting:
- If build fails, make sure all dependencies are installed
- Check that excel_compare.py is in the current directory
- Ensure you have write permissions in the current directory
"""
    
    with open("BUILD_INSTRUCTIONS.md", "w") as f:
        f.write(instructions)
    
    print("✅ Created BUILD_INSTRUCTIONS.md with detailed instructions")

def main():
    """Main function."""
    print("🚀 Excel File Comparator - Simple Executable Builder")
    print("=" * 50)
    
    # Check if main script exists
    if not os.path.exists("excel_compare.py"):
        print("❌ Error: excel_compare.py not found")
        print("Please run this script from the project directory")
        return
    
    # Install auto-py-to-exe
    if install_auto_py_to_exe():
        # Create manual instructions
        create_manual_instructions()
        
        # Launch GUI
        launch_auto_py_to_exe()
        
        print("\n📋 Alternative build methods:")
        print("1. Run: python build_exe.py (automated build)")
        print("2. Run: pyinstaller --onefile --windowed excel_compare.py (direct)")
        print("3. Check BUILD_INSTRUCTIONS.md for detailed instructions")
        
    else:
        print("❌ Failed to install auto-py-to-exe")
        print("Try manual installation: pip install auto-py-to-exe")

if __name__ == "__main__":
    main() 