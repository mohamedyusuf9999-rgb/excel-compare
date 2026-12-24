@echo off
rem Built with the help of Claude Sonnet 5.6
cd /d "%~dp0"
set PY=py
where py >nul 2>nul || set PY=python
%PY% -m pip install openpyxl pyinstaller
%PY% -m PyInstaller --onefile --windowed --clean --name ExcelCompare excel_compare.pyw
echo.
if exist dist\ExcelCompare.exe (echo Done. Your program is dist\ExcelCompare.exe) else (echo Build failed. Read the messages above.)
pause
