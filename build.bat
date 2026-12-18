@echo off
setlocal
cd /d "%~dp0"

echo Building EXE...
python -m PyInstaller --onefile --windowed --name "Jira Report Generator" main.py
if errorlevel 1 goto failed

echo Creating release folder...
if exist "dist\Jira Report Generator" rmdir /s /q "dist\Jira Report Generator"
mkdir "dist\Jira Report Generator"
if errorlevel 1 goto failed

move "dist\Jira Report Generator.exe" "dist\Jira Report Generator\"
if errorlevel 1 goto failed

copy /y "Status mapping.xlsx" "dist\Jira Report Generator\"
if errorlevel 1 goto failed

copy /y "config.json" "dist\Jira Report Generator\"
if errorlevel 1 goto failed

copy /y "config_defaults.json" "dist\Jira Report Generator\"
if errorlevel 1 goto failed

echo.
echo Build complete.
goto end

:failed
echo.
echo Build failed. Check the messages above.

:end
pause
endlocal
