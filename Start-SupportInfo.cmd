@echo off
setlocal
title Support Diagnostics
echo.
echo  Support-Diagnose / Support Diagnostics ...
echo.
echo  DE: Fuer vollstaendige Daten Rechtsklick auf diese Datei und
echo      "Als Administrator ausfuehren" waehlen.
echo  EN: For complete data right-click this file and choose
echo      "Run as administrator".
echo.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Collect-SupportInfo.ps1" %*
if errorlevel 1 (
    echo.
    echo  Das Skript wurde mit einem Fehler beendet.
    echo  The script ended with an error.
    pause
)
endlocal
