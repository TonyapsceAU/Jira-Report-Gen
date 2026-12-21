@echo off
setlocal
cd /d "%~dp0"

set "RELEASE=dist\Jira Report Generator"
set "ZIPFILE=dist\Jira Report Generator.zip"

echo Building EXE...
python -m PyInstaller --onefile --windowed --name "Jira Report Generator" main.py
if errorlevel 1 goto failed

echo Creating release folder...
if exist "%RELEASE%\" rmdir /s /q "%RELEASE%"
if exist "%RELEASE%\" goto failed
mkdir "%RELEASE%"
if errorlevel 1 goto failed

move "dist\Jira Report Generator.exe" "%RELEASE%\"
if errorlevel 1 goto failed

copy /y "Status mapping.xlsx" "%RELEASE%\"
if errorlevel 1 goto failed

copy /y "config.json" "%RELEASE%\"
if errorlevel 1 goto failed

copy /y "config_defaults.json" "%RELEASE%\"
if errorlevel 1 goto failed

echo Creating ZIP archive...
if exist "%ZIPFILE%" del /q "%ZIPFILE%"
if exist "%ZIPFILE%" goto failed
powershell -NoProfile -ExecutionPolicy Bypass -Command "Compress-Archive -LiteralPath 'dist\Jira Report Generator' -DestinationPath 'dist\Jira Report Generator.zip' -CompressionLevel Optimal"
if errorlevel 1 goto failed
if not exist "%ZIPFILE%" goto failed

echo.
echo Build complete.
echo Release folder: %RELEASE%
echo ZIP archive: %ZIPFILE%
goto end

:failed
echo.
echo Build or ZIP creation failed. Check the messages above.

:end
pause
endlocal
