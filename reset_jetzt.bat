@echo off
REM Reset: alle Laeufe zuruecksetzen und mit der aktuellen Config frisch beginnen.
REM Sichert state.json, best-of-data.json, historie.json und lauf.log mit Zeitstempel,
REM pausiert dabei den geplanten Task und fragt, ob gleich ein erster Lauf starten soll.
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0reset.ps1"
echo.
pause
