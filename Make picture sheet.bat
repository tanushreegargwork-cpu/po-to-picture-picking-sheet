@echo off
chcp 65001 >nul
setlocal
title PO picture sheet

if "%~1"=="" (
  echo.
  echo   Drag the purchase order .xlsx onto this file.
  echo.
  echo   Or from a Command Prompt window:
  echo       py po_picture_sheet.py "C:\path\to\PO.xlsx"
  echo.
  pause
  exit /b 1
)

where py >nul 2>nul
if %errorlevel%==0 (
  py -3 "%~dp0po_picture_sheet.py" "%~1"
) else (
  python "%~dp0po_picture_sheet.py" "%~1"
)

echo.
pause
