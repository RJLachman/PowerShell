@echo off
rem ===========================================================================
rem  GetAutoPilot.cmd - Windows Autopilot hardware hash uitlezen
rem
rem  Dubbelklik dit bestand (bijv. vanaf een USB-stick) of start het tijdens
rem  OOBE via Shift+F10. Het bestand:
rem    - vraagt zelf om beheerdersrechten (UAC) als dat nodig is;
rem    - zet GEEN WinRM / PowerShell Remoting aan;
rem    - start Get-AutopilotHardwareHash.ps1 uit dezelfde map met
rem      -ExecutionPolicy Bypass (alleen voor dit script);
rem    - voegt het apparaat toe aan AutopilotHWID.csv in dezelfde map;
rem    - sluit de computer NIET af (tenzij je -Shutdown meegeeft; dan volgt eerst een J/N-vraag).
rem
rem  Extra opties worden doorgegeven aan het PowerShell-script, bijvoorbeeld:
rem    GetAutoPilot.cmd -GroupTag Kantoor
rem    GetAutoPilot.cmd -Shutdown
rem ===========================================================================
setlocal EnableExtensions
title Windows Autopilot - hardware hash uitlezen

set "SCRIPT_DIR=%~dp0"
set "SELF=%~f0"
set "PS1=%SCRIPT_DIR%Get-AutopilotHardwareHash.ps1"
set "CSV=%SCRIPT_DIR%AutopilotHWID.csv"
set "PSEXE=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
set "HWID_ARGS=%*"

echo.
echo  ============================================================
echo   Windows Autopilot - hardware hash uitlezen
echo  ============================================================
echo.

if not exist "%PSEXE%" goto :NoPowerShell
if not exist "%PS1%" goto :NoScript

rem --- Beheerdersrechten controleren (fltmc werkt alleen met verhoogde rechten) ---
"%SystemRoot%\System32\fltmc.exe" >nul 2>&1
if not errorlevel 1 goto :Run

echo  Beheerdersrechten zijn nodig. Bevestig de UAC-vraag die nu verschijnt...
"%PSEXE%" -NoProfile -ExecutionPolicy Bypass -Command "$a = @{ FilePath = $env:SELF; Verb = 'RunAs' }; if ($env:HWID_ARGS) { $a.ArgumentList = $env:HWID_ARGS }; Start-Process @a"
if errorlevel 1 goto :ElevationFailed
rem Het verhoogde venster neemt het over; dit venster mag dicht.
exit /b 0

:Run
echo  Script : %PS1%
echo  CSV    : %CSV%
echo.
"%PSEXE%" -NoProfile -ExecutionPolicy Bypass -File "%PS1%" -OutputFile "%CSV%" -Append %*
set "RC=%ERRORLEVEL%"
echo.
echo  ============================================================
if "%RC%"=="0" goto :Ok
if "%RC%"=="1" goto :NoHash
if "%RC%"=="2" goto :CsvProblem
if "%RC%"=="3" goto :Prerequisite
if "%RC%"=="4" goto :Cancelled
echo   ONBEKENDE FOUT (exitcode %RC%). Bekijk de melding hierboven.
goto :End

:Ok
echo   GELUKT: het apparaat staat in AutopilotHWID.csv.
echo   Importeer het bestand in Intune: Apparaten ^> Windows ^> Inschrijving
echo   ^> Windows Autopilot ^> Apparaten ^> Importeren.
echo   Open en bewaar het bestand NIET in Excel (dat breekt de import).
goto :End

:NoHash
echo   MISLUKT: de hardware hash kon niet worden uitgelezen.
echo   Er is NIETS naar het CSV-bestand geschreven. Zie de melding hierboven
echo   en AutopilotHWID.log naast dit bestand.
goto :End

:CsvProblem
echo   MISLUKT: het CSV-bestand kon niet (veilig) worden bijgewerkt.
echo   Zie de melding hierboven en AutopilotHWID.log naast dit bestand.
goto :End

:Prerequisite
echo   MISLUKT: geen beheerdersrechten of geen volledige Windows (bijv. WinPE).
goto :End

:Cancelled
echo   AFGEBROKEN: er is niets gewijzigd.
goto :End

:NoPowerShell
echo  [FOUT] Windows PowerShell niet gevonden: %PSEXE%
set "RC=3"
goto :End

:NoScript
echo  [FOUT] Get-AutopilotHardwareHash.ps1 staat niet in dezelfde map als dit bestand:
echo         %SCRIPT_DIR%
echo         Zet beide bestanden samen in een map (bijv. op een USB-stick).
set "RC=3"
goto :End

:ElevationFailed
echo  [FOUT] Geen beheerdersrechten gekregen (UAC geweigerd of niet beschikbaar).
echo         Start dit bestand met rechtermuisklik ^> Als administrator uitvoeren.
set "RC=3"
goto :End

:End
echo  ============================================================
echo.
pause
exit /b %RC%
