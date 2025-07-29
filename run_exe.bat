@echo off
echo Starting Excel File Comparator...
echo.
if exist "dist\ExcelComparator.exe" (
    start "" "dist\ExcelComparator.exe"
) else (
    echo Error: ExcelComparator.exe not found in dist folder
    echo Please run build_exe.py first to create the executable
    pause
)
