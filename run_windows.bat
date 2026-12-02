@echo off
setlocal
cd /d "%~dp0"
if exist "dist\DBF_to_Excel.exe" (
    start "" "dist\DBF_to_Excel.exe"
) else (
    echo EXE belum dibuat. Jalankan build_windows.bat terlebih dahulu.
    pause
)
