@echo off

echo Building EXE...

python -m PyInstaller --onefile --windowed --name "Jira Report Generator" main.py

echo Creating release folder...

if exist "dist\Jira Report Generator" rmdir /s /q "dist\Jira Report Generator"

mkdir "dist\Jira Report Generator"

move "dist\Jira Report Generator.exe" "dist\Jira Report Generator\"

copy "Status mapping.xlsx" "dist\Jira Report Generator\"

echo Build complete.
pause