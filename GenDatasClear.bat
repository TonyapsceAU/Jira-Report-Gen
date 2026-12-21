@echo off
setlocal
cd /d "%~dp0"

set "CONFIG_FILE=%~dp0config.json"
if not exist "%CONFIG_FILE%" (
    echo ERROR: config.json not found.
    goto end
)

rem Read dev_tools.folder from JSON; refuse absolute or parent paths.
set "CACHE_FOLDER="
for /f "usebackq delims=" %%F in (`powershell -NoProfile -Command "$ErrorActionPreference='Stop'; $c=Get-Content -LiteralPath $env:CONFIG_FILE -Raw | ConvertFrom-Json; $n=[string]$c.dev_tools.folder; if ([string]::IsNullOrWhiteSpace($n) -or [IO.Path]::IsPathRooted($n) -or $n -match '(^|[\\/])\.\.([\\/]|$)' -or $n -match '[:*?<>|]' -or $n.Contains([char]34) -or $n -eq '.') { exit 1 }; Write-Output $n"`) do set "CACHE_FOLDER=%%F"
if not defined CACHE_FOLDER (
    echo ERROR: Invalid or missing dev_tools.folder in config.json.
    goto end
)

rem Protect project files from accidental deletion.
if /i "%CACHE_FOLDER%"=="build" goto unsafe
if /i "%CACHE_FOLDER%"=="dist" goto unsafe
if /i "%CACHE_FOLDER%"=="." goto unsafe

echo ====================================
echo   Jira Generated Data Cleanup
echo ====================================
echo.
echo This will permanently delete:
echo   - %CACHE_FOLDER%\ folder and its contents
echo   - All .docx files in this project folder
echo.
if errorlevel 2 goto cancelled

if exist "%CACHE_FOLDER%\" (
    echo Removing %CACHE_FOLDER% folder...
    rmdir /s /q "%CACHE_FOLDER%"
    if exist "%CACHE_FOLDER%\" echo WARNING: Could not fully remove %CACHE_FOLDER%.
)

for %%F in (*.docx) do (
    echo Deleting %%F...
    del /q "%%F"
)

echo.
echo Cleanup completed.
goto end

:unsafe
echo ERROR: Refusing to delete protected folder %CACHE_FOLDER%.
goto end

:cancelled
echo Cleanup cancelled.

:end
pause
endlocal
