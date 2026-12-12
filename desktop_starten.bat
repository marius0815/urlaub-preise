@echo off
REM Startet die Desktop-App (lokaler Webserver auf http://localhost:8130) und oeffnet den Browser.
REM Das Fenster offen lassen, solange die App benutzt wird; Schliessen beendet sie.
REM Der Hintergrund-Task laeuft unabhaengig davon weiter.
cd /d "%~dp0"
title Urlaubspreise Desktop
python desktop\server.py
pause
