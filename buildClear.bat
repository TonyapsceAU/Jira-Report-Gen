@echo off
setlocal
cd /d "%~dp0"

echo ============================
echo   PyInstaller Build Cleanup
echo ============================

if exist "build\" (
    echo Removing build folder...
    rmdir /s /q "build"
)

if exist "dist\" (
    echo Removing dist folder...
    rmdir /s /q "dist"
)

for %%F in (*.spec) do (
    echo Removing %%F...
    del /q "%%F"
)

echo.
echo Cleanup completed!
pause