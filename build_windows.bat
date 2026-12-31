@echo off
setlocal EnableDelayedExpansion
cd /d "%~dp0"
echo ============================================
echo          Chikoo PDF Tool v3.0.0 Builder
echo ============================================

set "PYTHON="
where py >nul 2>nul
if not errorlevel 1 (
  py -3.12 --version >nul 2>nul
  if not errorlevel 1 (
    set "PYTHON=py -3.12"
  ) else (
    py -3.11 --version >nul 2>nul
    if not errorlevel 1 (
      set "PYTHON=py -3.11"
    ) else (
      py -3 --version >nul 2>nul
      if not errorlevel 1 set "PYTHON=py -3"
    )
  )
)

if "!PYTHON!"=="" (
  where python >nul 2>nul
  if not errorlevel 1 (
    set "PYTHON=python"
  )
)

if "!PYTHON!"=="" (
  echo [ERROR] Python was not found on this PC.
  echo Install 64-bit Python 3.11 or 3.12 from python.org and check "Add python.exe to PATH".
  pause
  exit /b 1
)

echo Using !PYTHON!
!PYTHON! --version

if not exist .venv (
  echo Creating virtual environment...
  !PYTHON! -m venv .venv
  if errorlevel 1 (
    echo [ERROR] Failed to create virtual environment.
    pause
    exit /b 1
  )
)

call .venv\Scripts\activate.bat
if errorlevel 1 (
  echo [ERROR] Failed to activate virtual environment.
  pause
  exit /b 1
)

echo Upgrading pip and installing dependencies...
python -m pip install --upgrade pip
if errorlevel 1 goto fail

python -m pip install -r requirements.txt
if errorlevel 1 goto fail

echo Building Chikoo PDF Tool with PyInstaller...
set "ICON_ARGS="
if exist "assets\chikoo_icon.ico" set "ICON_ARGS=--icon assets\chikoo_icon.ico"
set "DATA_ARGS="
if exist "assets" set "DATA_ARGS=--add-data assets;assets"

python -m PyInstaller --noconfirm --clean --onedir --windowed ^
  --name "Chikoo PDF Tool" ^
  %ICON_ARGS% ^
  %DATA_ARGS% ^
  --version-file "windows_version_info.txt" ^
  --hidden-import PySide6.QtSvg ^
  --hidden-import fitz ^
  --hidden-import pymupdf ^
  --hidden-import docx ^
  --hidden-import pdf2docx ^
  --hidden-import pptx ^
  --hidden-import openpyxl ^
  --hidden-import PIL ^
  --hidden-import numpy ^
  --hidden-import onnxruntime ^
  --hidden-import rapidocr_onnxruntime ^
  --collect-all rapidocr_onnxruntime ^
  --collect-all onnxruntime ^
  --collect-all pdf2docx ^
  --collect-all docx ^
  --collect-all pptx ^
  chikoo_pdf_tool.py

if errorlevel 1 goto fail

if not exist "dist\Chikoo PDF Tool\Chikoo PDF Tool.exe" (
  echo [ERROR] Build finished without producing dist\Chikoo PDF Tool\Chikoo PDF Tool.exe
  goto fail
)

if exist "cert.pfx" (
  where signtool >nul 2>nul
  if not errorlevel 1 (
    echo Signing executable with cert.pfx...
    signtool sign /f "cert.pfx" /fd SHA256 /tr http://timestamp.acs.microsoft.com /td SHA256 "dist\Chikoo PDF Tool\Chikoo PDF Tool.exe"
  )
)

echo.
echo ============================================
echo BUILD COMPLETE!
echo Executable: dist\Chikoo PDF Tool\Chikoo PDF Tool.exe
echo ============================================
pause
exit /b 0

:fail
echo.
echo [BUILD FAILED] Review the error messages above.
echo Tip: Ensure internet access is available during the first dependency install,
echo and check that antivirus software is not blocking python.exe or PyInstaller.
pause
exit /b 1
