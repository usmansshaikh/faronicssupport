@echo off
setlocal EnableExtensions DisableDelayedExpansion

set "MSI_URL=https://oc.ninjarmm.com/agent/installer/bd08944a-bfcf-4532-af2c-a5d25a2211c6/16.0.10826/NinjaOne-Agent-CBCITYPublicPCs-Libraries-WINDOWSDESKTOP-x86-64.msi"
set "MSI_NAME=NinjaOne-Agent-CBCITYPublicPCs-Libraries-WINDOWSDESKTOP-x86-64.msi"
set "SERVICE=NinjaRMMAgent"
set "WORK_DIR=C:\ProgramData\NinjaOneInstall"
set "MSI_FILE=%WORK_DIR%\%MSI_NAME%"
set "LOG_FILE=%WORK_DIR%\NinjaOne-Script.log"
set "MSI_LOG=%WORK_DIR%\NinjaOne-MSI.log"
set "MIN_SIZE=50000000"
set "DFC=%SystemRoot%\SysWOW64\DFC.exe"

if not exist "%WORK_DIR%" mkdir "%WORK_DIR%"
call :log "===== NinjaOne install started on %COMPUTERNAME% ====="

rem --- Administrator check ---
fltmc >nul 2>&1
if errorlevel 1 (
    call :log "ERROR: script is not running as administrator."
    exit /b 5
)

rem --- Skip if already installed ---
sc query "%SERVICE%" >nul 2>&1
if not errorlevel 1 (
    call :log "NinjaOne is already installed. Nothing to do."
    exit /b 0
)

rem --- Stop if Deep Freeze is Frozen ---
if not exist "%DFC%" goto download
"%DFC%" get /ISFROZEN >nul 2>&1
set "DF_STATE=%ERRORLEVEL%"
call :log "Deep Freeze state code: %DF_STATE% [0=Thawed, 1=Frozen]"
if "%DF_STATE%"=="1" (
    call :log "ERROR: PC is Frozen. Reboot Thawed and run again."
    exit /b 20
)

:download
if exist "%MSI_FILE%" del /f /q "%MSI_FILE%"
call :log "Downloading installer..."
where curl.exe >nul 2>&1
if errorlevel 1 goto ps_download
curl.exe --fail --location --silent --show-error --retry 3 --retry-delay 10 --connect-timeout 30 --output "%MSI_FILE%" "%MSI_URL%" 2>>"%LOG_FILE%"
if not errorlevel 1 goto check_file
call :log "curl download failed. Trying PowerShell."

:ps_download
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; $ProgressPreference='SilentlyContinue'; [Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; Invoke-WebRequest -UseBasicParsing -Uri $env:MSI_URL -OutFile $env:MSI_FILE" >>"%LOG_FILE%" 2>&1
if errorlevel 1 (
    call :log "ERROR: download failed. Check access to oc.ninjarmm.com."
    exit /b 10
)

:check_file
set "SIZE=0"
for %%A in ("%MSI_FILE%") do set "SIZE=%%~zA"
if not defined SIZE set "SIZE=0"
call :log "Downloaded size: %SIZE% bytes"
if %SIZE% LSS %MIN_SIZE% (
    call :log "ERROR: file is missing or too small."
    exit /b 11
)

set "TRY=0"

:install
set /a TRY+=1
call :log "Running installer, attempt %TRY%..."
start "" /wait msiexec.exe /i "%MSI_FILE%" /qn /norestart /L*v "%MSI_LOG%"
set "RC=%ERRORLEVEL%"
call :log "msiexec exit code: %RC%"

if "%RC%"=="0" goto verify
if "%RC%"=="3010" goto verify
if "%RC%"=="1641" goto verify
if not "%RC%"=="1618" goto install_failed
if %TRY% GEQ 5 goto install_failed
call :log "Another installation is in progress. Retrying in 60 seconds."
ping -n 61 127.0.0.1 >nul
goto install

:install_failed
call :log "ERROR: install failed. See %MSI_LOG%"
exit /b %RC%

:verify
set "CHECK=0"

:verify_loop
sc query "%SERVICE%" 2>nul | find "RUNNING" >nul
if not errorlevel 1 goto success
set /a CHECK+=1
if %CHECK% GEQ 12 goto verify_failed
ping -n 11 127.0.0.1 >nul
goto verify_loop

:verify_failed
call :log "ERROR: installer finished but the %SERVICE% service is not running."
exit /b 12

:success
call :log "SUCCESS: NinjaOne is installed and running."
if "%RC%"=="3010" call :log "NOTE: a restart is needed to finish."
del /f /q "%MSI_FILE%" >nul 2>&1
exit /b 0

:log
echo %~1
>>"%LOG_FILE%" echo [%date% %time%] %~1
exit /b 0
