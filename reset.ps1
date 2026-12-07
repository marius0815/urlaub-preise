# Setzt alle Laeufe zurueck, damit mit einer neuen Konfiguration frisch begonnen wird:
# Tagesfortschritt (state.json), gesammelte Bestpreise (best-of-data.json),
# 7-Tage-Historie (historie.json) und Log (lauf.log) werden mit Zeitstempel gesichert
# (*.bak-JJJJ-MM-TT_HHMM) und dann entfernt. Excel/HTML/App erzeugt der naechste Lauf neu.
# Der geplante Task wird waehrenddessen pausiert und danach nur wieder aktiviert,
# wenn er vorher aktiv war.
# Aufruf:  reset_jetzt.bat  (oder powershell -ExecutionPolicy Bypass -File reset.ps1)
$ErrorActionPreference = "Stop"
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $dir
$TaskName = "cron-urlaubspreise"
$dateien = "state.json", "best-of-data.json", "historie.json", "lauf.log"

# Laeuft gerade eine Abfrage? Dann nicht dazwischenfunken.
$laeuft = Get-CimInstance Win32_Process -Filter "Name like 'python%'" |
    Where-Object { $_.CommandLine -match "flugpreise\.py" }
if ($laeuft) {
    Write-Host "Es laeuft gerade eine Abfrage (flugpreise.py). Bitte warten, bis sie fertig ist,"
    Write-Host "und den Reset dann erneut starten. Es wurde nichts veraendert."
    exit 1
}

# Task pausieren (Zustand merken, um ihn am Ende wiederherzustellen)
$task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
$warAktiv = $task -and $task.State -ne "Disabled"
if ($warAktiv) {
    Disable-ScheduledTask -TaskName $TaskName | Out-Null
    Write-Host "Task '$TaskName' pausiert."
}

try {
    $stempel = Get-Date -Format "yyyy-MM-dd_HHmm"
    $n = 0
    foreach ($d in $dateien) {
        if (Test-Path $d) {
            Copy-Item $d "$d.bak-$stempel"
            Remove-Item $d
            $n++
        }
    }
    Write-Host "$n Datei(en) gesichert (*.bak-$stempel) und zurueckgesetzt."

    $antwort = Read-Host "Ersten Lauf jetzt starten? (j/n)"
    if ($antwort -match "^[jJyY]") {
        Write-Host "Starte Flugpreis-Abfrage ..."
        python flugpreise.py
    }
}
finally {
    if ($warAktiv) {
        Enable-ScheduledTask -TaskName $TaskName | Out-Null
        Write-Host "Task '$TaskName' wieder aktiviert."
    } elseif ($task) {
        Write-Host "Task '$TaskName' war vorher pausiert und bleibt pausiert."
    }
}
