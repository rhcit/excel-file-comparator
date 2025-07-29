@echo off
echo Excel File Comparator - Executable Builder
echo ==========================================
echo.

echo Checking for Python...
python --version >nul 2>&1
if errorlevel 1 (
    echo Error: Python is not installed or not in PATH
    echo Please install Python and try again
    pause
    exit /b 1
)

echo Checking for main script...
if not exist "excel_compare.py" (
    echo Error: excel_compare.py not found
    echo Please run this script from the project directory
    pause
    exit /b 1
)

echo Installing PyInstaller...
pip install pyinstaller

echo Building executable...
pyinstaller --onefile --windowed --name=ExcelComparator excel_compare.py

if exist "dist\ExcelComparator.exe" (
    echo.
    echo ✅ Build successful!
    echo 📁 Executable location: dist\ExcelComparator.exe
    
    for %%A in ("dist\ExcelComparator.exe") do (
        set size=%%~zA
        set /a sizeMB=!size!/1024/1024
        echo 📊 Executable size: !sizeMB! MB
    )
    
    echo.
    echo 🎉 You can now run: dist\ExcelComparator.exe
    echo 💡 The executable is standalone and can be distributed
) else (
    echo.
    echo ❌ Build failed. Check the error messages above.
)

pause 