@echo off
rem Installeert het programma Exact Online-koppeling (venster met taal en installatiemap) en zet een snelkoppeling op het bureaublad.
rem Het installatievenster toont zelf eventuele fouten; dit consolevenster blijft verborgen.
if not exist "%~dp0scripts\installeer_eol.ps1" goto nietuitgepakt
start "" powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0scripts\installeer_eol.ps1"
exit /b 0

:nietuitgepakt
rem Gestart vanuit de zip (Verkenner pakt dan enkel dit bestand uit) of de map scripts ontbreekt.
powershell -NoProfile -Command "Add-Type -AssemblyName PresentationFramework; $e=[char]0xE9; [void][Windows.MessageBox]::Show('Pak de zip eerst uit (rechtsklik > Alles uitpakken) en start dan Installeer.cmd in de uitgepakte map.' + [char]10 + [char]10 + 'D' + $e + 'compressez d''abord le zip (clic droit > Extraire tout), puis lancez Installeer.cmd dans le dossier d' + $e + 'compress' + $e + '.' + [char]10 + [char]10 + 'Extract the zip first (right-click > Extract All), then run Installeer.cmd in the extracted folder.', 'Exact Online-koppeling', 'OK', 'Warning')"
exit /b 1