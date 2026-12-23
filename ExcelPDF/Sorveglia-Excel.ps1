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


# Riceve dalla pagina l'elenco degli Excel e lo scrive in excel-dai-video.txt.
# Ascolta solo su questo PC (localhost) e lavora in parallelo alla conversione.
$PORTA = 48710              # stessa porta di LIST_URL in excel-comune.js
$ricevitore = [powershell]::Create().AddScript({
    param($porta, $cartella)
    $lista = Join-Path $cartella 'excel-dai-video.txt'
    $utf8  = New-Object System.Text.UTF8Encoding($false)
    $ascolto = New-Object System.Net.HttpListener
    $ascolto.Prefixes.Add("http://localhost:$porta/")
    try { $ascolto.Start() } catch {
        Add-Content -Path (Join-Path $cartella 'registro.txt') -Encoding UTF8 `
            -Value ("{0}  ERRORE porta {1}: {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $porta, $_.Exception.Message)
        return
    }
    while ($true) {
        $r = $null
        try {
            $c = $ascolto.GetContext()
            $r = $c.Response
            $r.StatusCode = 403
            # "null" = pagina aperta da file: i siti web vengono rifiutati
            if ($c.Request.HttpMethod -eq 'POST' -and $c.Request.Headers['Origin'] -eq 'null') {
                $r.Headers.Add('Access-Control-Allow-Origin', 'null')
                $r.StatusCode = 500
                $testo = (New-Object System.IO.StreamReader($c.Request.InputStream, $utf8)).ReadToEnd()
                [System.IO.File]::WriteAllText($lista, $testo, $utf8)
                $r.StatusCode = 200
            }
        } catch {} finally { if ($r) { try { $r.Close() } catch {} } }
    }
}).AddArgument($PORTA).AddArgument($PSScriptRoot)
[void]$ricevitore.BeginInvoke()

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
