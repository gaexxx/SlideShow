# Crea l'attivita' "SlideShow - Excel in PDF": all'accesso a Windows avvia in background
# Sorveglia-Excel.ps1, che riconverte ogni Excel in PDF appena viene salvato.
$ErrorActionPreference = 'Stop'
$nome = 'SlideShow - Excel in PDF'
$vbs  = Join-Path $PSScriptRoot 'Avvio-nascosto.vbs'

# Se era gia' installata (anche la versione vecchia), la ferma prima di sostituirla
if (Get-ScheduledTask -TaskName $nome -ErrorAction SilentlyContinue) {
    Stop-ScheduledTask -TaskName $nome -ErrorAction SilentlyContinue
}
Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" -ErrorAction SilentlyContinue |
    Where-Object { $_.CommandLine -like '*Sorveglia-Excel.ps1*' } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }

$azione = New-ScheduledTaskAction -Execute 'wscript.exe' -Argument "`"$vbs`"" -WorkingDirectory $PSScriptRoot

# Parte all'accesso a Windows. Il controllo ogni 10 minuti serve solo a riavviarla
# se per qualche motivo si e' chiusa (se e' gia' attiva non ne parte una seconda).
$utenteNome = "$env:USERDOMAIN\$env:USERNAME"
$accesso = New-ScheduledTaskTrigger -AtLogOn -User $utenteNome
$controllo = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 10)

$impostazioni = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -StartWhenAvailable `
    -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit ([TimeSpan]::Zero)

# Gira con l'utente collegato (Excel ha bisogno di una sessione aperta)
$utente = New-ScheduledTaskPrincipal -UserId $utenteNome -LogonType Interactive -RunLevel Limited

Register-ScheduledTask -TaskName $nome -Action $azione -Trigger @($accesso, $controllo) `
    -Settings $impostazioni -Principal $utente -Force | Out-Null

Start-ScheduledTask -TaskName $nome

Write-Host ''
Write-Host "Fatto: da adesso ogni Excel dell'elenco viene convertito in PDF appena lo salvi." -ForegroundColor Green
Write-Host "I PDF finiscono in: $(Join-Path $PSScriptRoot 'PDF')"
Write-Host "Eventuali errori sono scritti in: $(Join-Path $PSScriptRoot 'registro.txt')"
