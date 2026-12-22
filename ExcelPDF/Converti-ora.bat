@echo off
echo Converto subito tutti gli Excel in PDF...
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Esporta-Excel-PDF.ps1" -Forza
echo.
pause
