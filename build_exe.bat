@echo off
echo ========================================
echo   Build Excel Merge Tool to EXE
echo ========================================
echo.

:: Check Python
python --version >nul 2>&1
if errorlevel 1 (
    echo LOI: Khong tim thay Python!
    echo Vui long cai Python va them vao PATH
    pause
    exit /b 1
)

echo [1/3] Dang cai dat PyInstaller...
python -m pip install pyinstaller

echo.
echo [2/3] Dang build EXE file...
echo     (Co the mat 1-2 phut)
echo.

:: Build voi python -m PyInstaller (khong can PATH)
python -m PyInstaller --onefile --windowed --name "ExcelMergeTool" excel_merge_tool.py

echo.
echo ========================================
if exist "dist\ExcelMergeTool.exe" (
    echo THANH CONG! File EXE da duoc tao tai:
    echo.
    echo   dist\ExcelMergeTool.exe
    echo.
    echo [3/3] Dang mo folder chua file EXE...
    explorer dist
    echo.
    echo Copy file nay va share cho team!
) else (
    echo THAT BAI! Vui long kiem tra loi phia tren.
    echo.
    echo Thu chay thu cong trong cmd:
    echo   python -m pip install pyinstaller
    echo   python -m PyInstaller --onefile --windowed excel_merge_tool.py
)
echo ========================================
pause
