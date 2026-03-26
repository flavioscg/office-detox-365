@echo off
setlocal enableextensions

:: -----------------------------------------------------------------------------
:: eseguimi.cmd
:: Avvia lo script PowerShell con privilegi amministrativi.
:: Se non elevato, si rilancia con UAC. Registra exit code finale.
:: -----------------------------------------------------------------------------

set SCRIPT_DIR=%~dp0
set PS1=%SCRIPT_DIR%Install-M365.ps1

if not exist "%PS1%" (
  echo [ERRORE] File non trovato: "%PS1%"
  echo Copiare questo CMD nella stessa cartella di Install-M365.ps1 e riprovare.
  exit /b 2
)

:: --- Verifica privilegi amministrativi ---
whoami /groups | find "S-1-16-12288" >nul 2>&1
if errorlevel 1 (
  echo [INFO] Elevazione UAC richiesta...
  powershell -NoProfile -Command "Start-Process -FilePath '%ComSpec%' -ArgumentList '/c \"\"%~f0\"\"' -Verb RunAs"
  exit /b
)

echo [INFO] Avvio Install-M365.ps1...
powershell -NoProfile -ExecutionPolicy Bypass -File "%PS1%"
set EXITCODE=%ERRORLEVEL%
echo [INFO] Script terminato con ExitCode %EXITCODE%.
exit /b %EXITCODE%