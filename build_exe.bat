@echo off
chcp 65001 >nul
setlocal

cd /d "%~dp0"

echo Building BuyerReports.exe...
echo.

set "PYTHON_CMD="
py -3 --version >nul 2>nul
if not errorlevel 1 set "PYTHON_CMD=py -3"
if not defined PYTHON_CMD (
    python --version >nul 2>nul
    if not errorlevel 1 set "PYTHON_CMD=python"
)

if not defined PYTHON_CMD (
    echo No Python runtime found.
    echo Please install Python 3, or make sure python.exe is available in PATH.
    echo.
    pause
    exit /b 1
)

echo Using Python command: %PYTHON_CMD%
echo.

%PYTHON_CMD% -m pip install -r requirements.txt pyinstaller
if errorlevel 1 (
    echo.
    echo Build failed while installing dependencies.
    pause
    exit /b 1
)

if exist build rmdir /s /q build
if exist release\BuyerReports rmdir /s /q release\BuyerReports

%PYTHON_CMD% -m PyInstaller ^
  --clean ^
  --onedir ^
  --windowed ^
  --add-data "%~dp0assets;assets" ^
  --hidden-import tkinter ^
  --hidden-import tkinter.ttk ^
  --hidden-import tkinter.messagebox ^
  --hidden-import PIL.ImageTk ^
  --hidden-import PIL._tkinter_finder ^
  --hidden-import tkinterdnd2 ^
  --collect-all tkinterdnd2 ^
  --name BuyerReports ^
  --distpath release ^
  --workpath build ^
  --specpath build ^
  generate_buyer_reports.py
if errorlevel 1 (
    echo.
    echo Build failed while creating the exe.
    pause
    exit /b 1
)

if not exist release\BuyerReports\input mkdir release\BuyerReports\input
if not exist release\BuyerReports\input\AVTC mkdir release\BuyerReports\input\AVTC
if not exist release\BuyerReports\input\AVTC\DPS_PP mkdir release\BuyerReports\input\AVTC\DPS_PP
if not exist release\BuyerReports\input\AVTC\CTB mkdir release\BuyerReports\input\AVTC\CTB
if not exist release\BuyerReports\input\RAKEN mkdir release\BuyerReports\input\RAKEN
if not exist release\BuyerReports\input\RAKEN\DPS_PP mkdir release\BuyerReports\input\RAKEN\DPS_PP
if not exist release\BuyerReports\input\RAKEN\CTB mkdir release\BuyerReports\input\RAKEN\CTB
if not exist release\BuyerReports\output mkdir release\BuyerReports\output
if not exist release\BuyerReports\output\AVTC mkdir release\BuyerReports\output\AVTC
if not exist release\BuyerReports\output\AVTC\DPS_PP mkdir release\BuyerReports\output\AVTC\DPS_PP
if not exist release\BuyerReports\output\AVTC\CTB mkdir release\BuyerReports\output\AVTC\CTB
if not exist release\BuyerReports\output\RAKEN mkdir release\BuyerReports\output\RAKEN
if not exist release\BuyerReports\output\RAKEN\DPS_PP mkdir release\BuyerReports\output\RAKEN\DPS_PP
if not exist release\BuyerReports\output\RAKEN\CTB mkdir release\BuyerReports\output\RAKEN\CTB
copy /Y "Windows執行檔(exe)使用說明.txt" "release\BuyerReports\Windows執行檔(exe)使用說明.txt" >nul
copy /Y "buyer_reports.ini" "release\BuyerReports\buyer_reports.ini" >nul
if exist "AVTC_ctb_eta_days.ini" copy /Y "AVTC_ctb_eta_days.ini" "release\BuyerReports\AVTC_ctb_eta_days.ini" >nul
if exist "Raken_ctb_vendor_code_days.ini" copy /Y "Raken_ctb_vendor_code_days.ini" "release\BuyerReports\Raken_ctb_vendor_code_days.ini" >nul

echo.
echo Done.
echo Release folder:
echo %cd%\release\BuyerReports
echo.
pause
