@echo off
setlocal
cd /d "%~dp0"

echo ==========================================
echo   DBF TO EXCEL CONVERTER - IT2031 V6
echo ==========================================
echo.

where py >nul 2>nul
if errorlevel 1 (
    echo Python tidak ditemukan.
    echo Instal Python 3.11+ terlebih dahulu.
    pause
    exit /b 1
)

py -3.11 -m pip install --upgrade pip
if errorlevel 1 goto :error

py -3.11 -m pip install -r requirements.txt
if errorlevel 1 goto :error

py -3.11 -m PyInstaller --noconfirm --clean --windowed --onefile --name DBF_to_Excel --collect-all dbfread app.py
if errorlevel 1 goto :error

echo.
echo BUILD BERHASIL.
echo File EXE: %CD%\dist\DBF_to_Excel.exe
pause
exit /b 0

:error
echo.
echo BUILD GAGAL. Periksa pesan error di atas.
pause
exit /b 1
