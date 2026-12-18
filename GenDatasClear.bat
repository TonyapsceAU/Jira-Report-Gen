@echo off
setlocal
cd /d "%~dp0"

echo ====================================
echo   Jira Generated Data Cleanup
echo ====================================
echo.
echo This will permanently delete:
echo   - images\ folder and its contents
 echo   - All .docx files in this folder
 echo.
choice /c YN /m "Continue"
if errorlevel 2 goto cancelled

if exist "images\" (
    echo Removing images folder...
    rmdir /s /q "images"
)

for %%F in (*.docx) do (
    echo Deleting %%F...
    del /q "%%F"
)

echo.
echo Cleanup completed.
goto end

:cancelled
echo Cleanup cancelled.

:end
pause
endlocal
