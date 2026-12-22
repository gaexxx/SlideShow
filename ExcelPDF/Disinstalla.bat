@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "Stop-ScheduledTask -TaskName 'SlideShow - Excel in PDF' -ErrorAction SilentlyContinue; Unregister-ScheduledTask -TaskName 'SlideShow - Excel in PDF' -Confirm:$false; Get-CimInstance Win32_Process -Filter \"Name='powershell.exe'\" | Where-Object { $_.CommandLine -like '*Sorveglia-Excel.ps1*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }; Write-Host 'Conversione automatica disattivata.'"
echo.
pause
