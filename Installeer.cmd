@echo off
rem Installeert het programma Exact Online-koppeling naar C:\Tools\<deze mapnaam> en zet een snelkoppeling op het bureaublad.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\installeer_eol.ps1"
if errorlevel 1 pause
