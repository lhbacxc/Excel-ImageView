@echo off
title ExcelImageView - Install
echo Installing ExcelImageView add-in for current user (no admin required)...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1"
set RC=%ERRORLEVEL%
echo.
if not "%RC%"=="0" echo [FAILED] exit code %RC% - see messages above.
if "%RC%"=="0" echo [OK] Installed. Restart Excel to take effect.
echo.
pause
