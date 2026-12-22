<#
  Sorveglia-Excel.ps1
  Resta acceso in background (lo avvia l'Utilita' di pianificazione, vedi Installa.bat).
  Ogni 5 secondi controlla gli Excel degli elenchi: appena uno viene salvato,
  lo riconverte in PDF. Gli Excel indicati come link web vengono riconvertiti ogni 10 minuti.
#>
$ErrorActionPreference = 'Continue'

$SECONDI_CONTROLLO = 5      # ogni quanto controllare se un Excel e' stato salvato
$MINUTI_WEB        = 10     # ogni quanto riconvertire gli Excel indicati come link web

$esporta = Join-Path $PSScriptRoot 'Esporta-Excel-PDF.ps1'

# Una sola copia in esecuzione
$guardia = New-Object System.Threading.Mutex($false, 'Local\SlideShow_SorvegliaExcel')
if (-not $guardia.WaitOne(0)) { return }

$ultimoWeb = [datetime]::MinValue
try {
    while ($true) {
        try {
            if (((Get-Date) - $ultimoWeb).TotalMinutes -ge $MINUTI_WEB) {
                & $esporta -ConWeb
                $ultimoWeb = Get-Date
            } else {
                & $esporta
            }
        } catch {
            try {
                Add-Content -Path (Join-Path $PSScriptRoot 'registro.txt') -Encoding UTF8 `
                    -Value ("{0}  ERRORE sorveglianza: {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $_.Exception.Message)
            } catch {}
        }
        Start-Sleep -Seconds $SECONDI_CONTROLLO
    }
} finally {
    $guardia.ReleaseMutex()
    $guardia.Dispose()
}
