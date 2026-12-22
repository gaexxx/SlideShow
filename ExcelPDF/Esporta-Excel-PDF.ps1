<#
  Esporta-Excel-PDF.ps1
  Legge gli elenchi "excel-da-convertire.txt" (scritto a mano) e "excel-dai-video.txt"
  (scritto in automatico da Schermo.html/Gestione.html), apre ogni Excel in sola lettura,
  lo salva in PDF nella cartella "PDF" e richiude Excel.
  Viene richiamato ogni pochi secondi da Sorveglia-Excel.ps1: se un Excel non e' cambiato
  esce subito senza aprire Excel.

  Parametri:
    -Forza   riconverte tutti i file anche se non sono cambiati (Converti-ora.bat)
    -ConWeb  riconverte anche gli Excel indicati come link web (non si puo' sapere se sono cambiati)
#>
param([switch]$Forza, [switch]$ConWeb)

# Memoria tra un controllo e l'altro (resta finche' Sorveglia-Excel.ps1 e' in esecuzione)
if (-not $global:SS_Segnalati) { $global:SS_Segnalati = @{} }   # file mancanti gia' scritti nel registro
if (-not $global:SS_Errori)    { $global:SS_Errori = @{} }      # file andati in errore: quando e con quale versione

$ErrorActionPreference = 'Stop'

$base    = $PSScriptRoot
$cfgFiles = @((Join-Path $base 'excel-da-convertire.txt'), (Join-Path $base 'excel-dai-video.txt'))
$outDir  = Join-Path $base 'PDF'
$logFile = Join-Path $base 'registro.txt'

function Scrivi-Log([string]$msg) {
    $riga = "{0}  {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $msg
    Write-Host $riga
    try {
        # tiene il registro sotto i ~500 KB
        if ((Test-Path $logFile) -and (Get-Item $logFile).Length -gt 500KB) {
            $ultime = Get-Content $logFile -Tail 2000
            Set-Content -Path $logFile -Value $ultime -Encoding UTF8
        }
        Add-Content -Path $logFile -Value $riga -Encoding UTF8
    } catch {}
}

function Pulisci-Nome([string]$s) {
    $s = $s -replace '[\\/:*?"<>|]', '_'
    return $s.Trim().TrimEnd('.')
}

function Togli-Virgolette([string]$s) {
    $s = $s.Trim()
    $s = $s.Trim([char]0x22, [char]0x27, [char]0x201C, [char]0x201D, [char]0x2018, [char]0x2019)
    return $s.Trim()
}

# ---- Evita due esecuzioni contemporanee ----
$mutex = New-Object System.Threading.Mutex($false, 'Local\SlideShow_ExcelPDF')
if (-not $mutex.WaitOne(0)) {
    Scrivi-Log 'Conversione gia'' in corso, salto questo giro.'
    return
}

$excel = $null
try {
    if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

    # ---- Legge l'elenco ----
    $voci = @()
    $righe = @()
    foreach ($f in $cfgFiles) {
        if (Test-Path $f) { $righe += @(Get-Content -Path $f -Encoding UTF8) }
    }
    $visti = @{}
    foreach ($riga in $righe) {
        $r = $riga.Trim()
        if ($r -eq '' -or $r.StartsWith('#')) { continue }
        $parti  = $r.Split('|')
        $src    = Togli-Virgolette $parti[0]
        $foglio = if ($parti.Count -gt 1) { Togli-Virgolette $parti[1] } else { '' }
        if ($src -eq '') { continue }

        $eUrl = $src -match '^https?://'
        if ($eUrl) {
            $nomeFile = [Uri]::UnescapeDataString(([Uri]$src).Segments[-1])
        } else {
            $nomeFile = [IO.Path]::GetFileName($src)
        }
        $nomeBase = [IO.Path]::GetFileNameWithoutExtension($nomeFile)
        if ($foglio -ne '') { $nomeBase = "$nomeBase - $foglio" }
        $pdf = Join-Path $outDir ((Pulisci-Nome $nomeBase) + '.pdf')

        if ($visti.ContainsKey($pdf)) { continue }   # stesso Excel in entrambi gli elenchi
        $visti[$pdf] = $true
        $voci += [pscustomobject]@{ Src = $src; Foglio = $foglio; Pdf = $pdf; Url = $eUrl }
    }

    if ($voci.Count -eq 0) {
        Scrivi-Log 'Nessun Excel nell''elenco.'
        return
    }

    # ---- Salta i file locali non modificati dall'ultima conversione ----
    $daFare = @()
    $adesso = Get-Date
    foreach ($v in $voci) {
        if ($v.Url) {
            if ($Forza -or $ConWeb -or -not (Test-Path $v.Pdf)) { $daFare += $v }
            continue
        }
        if (-not (Test-Path $v.Src)) {
            if (-not $global:SS_Segnalati.ContainsKey($v.Src)) {
                Scrivi-Log "ERRORE  $($v.Src): file non trovato"
                $global:SS_Segnalati[$v.Src] = $true
            }
            continue
        }
        $global:SS_Segnalati.Remove($v.Src)
        $modificato = (Get-Item $v.Src).LastWriteTime

        if (-not $Forza) {
            # Excel sta ancora salvando: riprova al prossimo controllo
            if (($adesso - $modificato).TotalSeconds -lt 3) { continue }
            # Ultimo tentativo fallito sulla stessa versione: riprova solo dopo 10 minuti
            $err = $global:SS_Errori[$v.Pdf]
            if ($err -and $err.Versione -eq $modificato -and ($adesso - $err.Quando).TotalMinutes -lt 10) { continue }
        }

        if ($Forza -or -not (Test-Path $v.Pdf) -or $modificato -gt (Get-Item $v.Pdf).LastWriteTime) {
            $v | Add-Member -NotePropertyName Versione -NotePropertyValue $modificato
            $daFare += $v
        }
    }
    if ($daFare.Count -eq 0) { return }

    # ---- Apre Excel nascosto ----
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false
    $excel.AskToUpdateLinks = $false
    try { $excel.AutomationSecurity = 3 } catch {}   # macro disattivate

    foreach ($v in $daFare) {
        $wb = $null
        $tmp = "$($v.Pdf).tmp.pdf"
        try {
            if (-not $v.Url -and -not (Test-Path $v.Src)) { throw "file non trovato" }

            # Open(percorso, UpdateLinks=0, ReadOnly=true)
            $wb = $excel.Workbooks.Open($v.Src, 0, $true)

            if (Test-Path $tmp) { Remove-Item $tmp -Force }
            if ($v.Foglio -ne '') {
                $ws = $wb.Worksheets.Item($v.Foglio)
                $ws.ExportAsFixedFormat(0, $tmp)          # 0 = PDF
            } else {
                $wb.ExportAsFixedFormat(0, $tmp)          # tutti i fogli
            }
            $wb.Close($false)
            $wb = $null

            # Sostituisce il PDF solo a conversione finita (la TV non vede mai un file a meta')
            $ok = $false
            for ($i = 0; $i -lt 5 -and -not $ok; $i++) {
                try { Move-Item -Path $tmp -Destination $v.Pdf -Force; $ok = $true }
                catch { Start-Sleep -Seconds 2 }
            }
            if (-not $ok) { throw "il PDF di destinazione e' bloccato da un altro programma" }

            $global:SS_Errori.Remove($v.Pdf)
            Scrivi-Log "OK  $($v.Src)$(if ($v.Foglio) { " [$($v.Foglio)]" })  ->  $($v.Pdf)"
        } catch {
            Scrivi-Log "ERRORE  $($v.Src)$(if ($v.Foglio) { " [$($v.Foglio)]" }): $($_.Exception.Message)"
            $global:SS_Errori[$v.Pdf] = [pscustomobject]@{ Quando = Get-Date; Versione = $v.Versione }
            if ($wb -ne $null) { try { $wb.Close($false) } catch {} }
            if (Test-Path $tmp) { Remove-Item $tmp -Force -ErrorAction SilentlyContinue }
        }
    }
} catch {
    Scrivi-Log "ERRORE generale: $($_.Exception.Message)"
    # es. Excel non si avvia: non riprova questi file per 10 minuti (evita di riempire il registro)
    foreach ($v in @($daFare)) {
        if ($v) { $global:SS_Errori[$v.Pdf] = [pscustomobject]@{ Quando = Get-Date; Versione = $v.Versione } }
    }
} finally {
    if ($excel -ne $null) {
        try { $excel.Quit() } catch {}
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
        $excel = $null
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
    $mutex.ReleaseMutex()
    $mutex.Dispose()
}
