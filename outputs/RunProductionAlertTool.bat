@echo off
chcp 65001 >nul
setlocal

echo Production Alert Tool
echo.
echo Please enter the folder that contains the daily Excel reports.
echo The tool will read all .xlsx files in that folder and will not modify them.
echo.
set /p INPUT_DIR=Input folder: 
if "%INPUT_DIR%"=="" (
  echo No input folder was provided.
  pause
  exit /b 1
)

echo.
echo Please enter the output folder.
echo If left blank, the result will be saved to your Desktop.
echo.
set /p OUTPUT_DIR=Output folder: 
if "%OUTPUT_DIR%"=="" set "OUTPUT_DIR=%USERPROFILE%\Desktop\ProductionAlertResult"

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0ProductionAlertTool.ps1" -InputPath "%INPUT_DIR%" -OutputDir "%OUTPUT_DIR%"

echo.
echo Done. Please check the output folder:
echo %OUTPUT_DIR%
pause
