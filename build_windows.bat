@echo off
chcp 65001 >nul
echo ============================================
echo   InverScan Windows 10/11 EXE ^& Setup Builder
echo ============================================
echo.

python --version >nul 2>&1
if errorlevel 1 (
    echo [XATO] Python topilmadi! python.org dan Python 3.11+ o'rnating.
    pause
    exit /b 1
)

echo [1/4] Virtual muhit va kutubxonalar o'rnatilmoqda...
if not exist .venv (
    python -m venv .venv
)
call .venv\Scripts\activate.bat
python -m pip install --upgrade pip
pip install -r requirements.txt pyinstaller

echo.
echo [2/4] PyInstaller (--onedir, --noupx) orqali InverScan.exe yig'ilmoqda...
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
pyinstaller --noconfirm --clean InverScan.spec
if errorlevel 1 (
    echo [XATO] PyInstaller xatolik berdi!
    pause
    exit /b 1
)

echo.
echo [3/4] Inno Setup 6 tekshirilmoqda...
set ISCC=""
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set ISCC="%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist "%LocalAppData%\Programs\Inno Setup 6\ISCC.exe" set ISCC="%LocalAppData%\Programs\Inno Setup 6\ISCC.exe"

if %ISCC%=="" (
    echo [OGOHLANTIRISH] Inno Setup 6 topilmadi.
    echo Tayyor dastur papkasi: dist\InverScan\InverScan.exe
    echo Setup installer yasash uchun Inno Setup 6 o'rnating: https://jrsoftware.org/isdl.php
    pause
    exit /b 0
)

echo [4/4] InverScan_Setup.exe yaratilmoqda...
%ISCC% installer.iss
if errorlevel 1 (
    echo [XATO] Inno Setup xatolik berdi!
    pause
    exit /b 1
)

echo.
echo ============================================
echo   TAYYOR!
echo   Installer: dist_installer\InverScan_Setup.exe
echo   Portable:  dist\InverScan\InverScan.exe
echo ============================================
pause
