@echo off
setlocal
title 1e-lijn Triage Toolkit
set "SCRIPTS=%~dp0scripts"
set "PS=powershell.exe -NoProfile -ExecutionPolicy Bypass -File"

:menu
cls
echo ==================================================
echo   1e-LIJN TRIAGE TOOLKIT          (alleen-lezen)
echo ==================================================
echo.
echo   [1] Basis-triage        systeem, netwerk, M365, Entra, Office
echo   [2] Netwerk diepte      wifi, latency, DNS, proxy, VPN, klok
echo   [3] Outlook en Teams    profielen, OST, add-ins, autodiscover
echo   [4] Printers            spooler, jobs, bereikbaarheid
echo   [5] Beveiliging         Defender, BitLocker, updates, admins
echo.
echo   [O] Open rapportenmap
echo   [Q] Afsluiten
echo.
choice /C 12345OQ /N /M "Keuze: "
set "K=%ERRORLEVEL%"

if "%K%"=="1" set "SCRIPT=1-Triage.ps1"
if "%K%"=="2" set "SCRIPT=2-Netwerk.ps1"
if "%K%"=="3" set "SCRIPT=3-Outlook-Teams.ps1"
if "%K%"=="4" set "SCRIPT=4-Printers.ps1"
if "%K%"=="5" set "SCRIPT=5-Beveiliging.ps1"
if "%K%"=="6" goto openmap
if "%K%"=="7" goto einde

cls
%PS% "%SCRIPTS%\%SCRIPT%" -Vraag
echo.
pause
goto menu

:openmap
if not exist "%TEMP%\Triage" mkdir "%TEMP%\Triage"
start "" explorer.exe "%TEMP%\Triage"
goto menu

:einde
endlocal
exit /b 0
