@echo off
title ExcelImageView - Uninstall
echo Removing ExcelImageView add-in...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0uninstall.ps1"
set RC=%ERRORLEVEL%
echo.
if not "%RC%"=="0" echo [FAILED] exit code %RC% - see messages above.
if "%RC%"=="0" echo [OK] Uninstalled.
echo.
pause
