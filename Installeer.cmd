@echo off
rem Installeert het programma Exact Online-koppeling naar C:\Tools\<deze mapnaam> en zet een snelkoppeling op het bureaublad.
rem Het installatievenster toont zelf eventuele fouten; dit consolevenster blijft verborgen.
start "" powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0scripts\installeer_eol.ps1"
