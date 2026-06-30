@echo off
echo =======================================
echo Starting Build: Excel to CSV Converter (Drag and Drop)
echo =======================================

echo.
echo [1/2] Installing required libraries...
pip install pandas openpyxl pywin32 pyinstaller tkinterdnd2

echo.
echo [2/2] Compiling to EXE with PyInstaller...
pyinstaller --noconsole --onefile --collect-data tkinterdnd2 xlsx2csv_app.py

echo.
echo =======================================
echo Build Completed Successfully!
echo Please check the 'dist' folder for xlsx2csv_app.exe
echo =======================================
pause
