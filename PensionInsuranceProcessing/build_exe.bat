@echo off
REM Build unified standalone Windows executable (InsurancePortfolioProcessor.exe)
REM Includes BOTH Module 1 (Portfolio Holdings Processing) and Module 2 (MD Capture).

cd /d "%~dp0"
python -m PyInstaller --noconfirm --onefile --windowed --name "InsurancePortfolioProcessor" ^
  --paths "..\Mdcapture" ^
  --hidden-import openpyxl ^
  --hidden-import pypdfium2 ^
  --hidden-import pdfplumber ^
  --hidden-import cleaner ^
  --hidden-import matcher ^
  --hidden-import classifier ^
  --hidden-import pipeline ^
  --hidden-import capture_md_pipeline ^
  gui.py

if %ERRORLEVEL% EQU 0 (
    echo.
    echo Build succeeded! Executable is at: dist\InsurancePortfolioProcessor.exe
    copy /Y "dist\InsurancePortfolioProcessor.exe" "InsurancePortfolioProcessor.exe" >nul
    echo Copied InsurancePortfolioProcessor.exe into PensionInsuranceProcessing\
) else (
    echo Build failed! Ensure PyInstaller is installed: pip install pyinstaller
)
pause
