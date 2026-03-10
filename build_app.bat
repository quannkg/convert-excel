@echo off
echo [*] Installing Dependencies...
pip install pandas openpyxl thefuzz PyInstaller

echo [*] Building ExcelConverterTool.exe...
python -m PyInstaller --noconfirm --onefile --windowed --name "ExcelConverterTool" --add-data "tool-config.json;." src\main.py

echo [*] Copying built application to root...
copy dist\ExcelConverterTool.exe ..\ExcelConverterTool.exe

echo [!] Done! Your application is ready at the root folder.
pause
