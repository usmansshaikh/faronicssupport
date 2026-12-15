<#
  Post-imaging iCAM Workstation Control Client install, rename and iCAM client configuration  (version 3)
  Run as a Deep Freeze Cloud post-imaging task (runs as SYSTEM, no domain credentials needed).

  What it does, in this order
  1. Reads the BIOS serial number and looks it up in the table below.
  2. On library customer PCs (Role CLIENT), installs the iCAM Workstation Control Client
     if it is not already installed (see "iCAM Workstation install"). The iCAM Print
     Client is NOT installed by this script.
  3. On CLIENT PCs, points the iCAM Cafe Client and Print Client at the site's admin PC
     (same site code, ending -201). The values are written to both the 64-bit registry
     view and the WOW6432Node (32-bit) view, because the iCAM client may be a 32-bit
     program.
  4. If the iCAM Workstation Control Client does not look installed yet, or the values do
     not read back correctly, it registers a scheduled task (LBE-iCAM-RegFix) that keeps
     re-trying the install (if needed) and re-applying the values until the client is
     installed and the values are correct (see "Retry task").
  5. Renames the PC.
  6. Restarts ONCE, at the very end, if the rename actually happened OR the iCAM install
     reported that a reboot is needed (MSI exit code 1641 or 3010). Before it restarts it
     waits (up to about 10 minutes) for other installers to finish.

  iCAM Workstation install
  - Downloads https://updates.imil.uk/versions/WC/WCClient5100.zip (TLS 1.2) into
    C:\ProgramData\Faronics\iCAMDeploy, extracts it, finds the MSI named exactly
    "iCAM Workstation Control Client 5.10.1.0 SSL.msi" and installs it silently with
    msiexec /qn /norestart, so the MSI can never restart the PC by itself.
  - Skipped if a program matching the Workstation Control Client detection pattern is
    already in the uninstall list, so running it again is safe (idempotent).
  - An install failure never stops the script: the error is logged, the registry values
    are still written and the retry task is registered to try the install again.
  - The iCAM Print Client is neither installed nor uninstalled by this script.
  - MSI log: C:\ProgramData\Faronics\iCAMDeploy\WorkstationClient.log (plus a numbered
    log for each retry-task install).

  IMPORTANT - remove the separate iCAM install task
  If the Deep Freeze Cloud post-imaging task list still has the separate iCAM install
  script (the one that installed the Workstation Control Client AND the Print Client),
  remove that task. Otherwise iCAM is installed twice and the Print Client gets installed
  even though it is not wanted.

  Restart rules
  - Every other step is finished before any restart is considered.
  - No restart if the name already matched and the iCAM install did not ask for a reboot.
  - $RestartMode = 'Script' : this script restarts the PC itself (default).
  - $RestartMode = 'None'   : this script never restarts; it only logs that a restart is
                              needed, so Deep Freeze Cloud or an admin can do it.
  - If someone else has already scheduled a restart, shutdown.exe returns error 1190 and
    this script does not schedule a second one.
  - If the rename itself fails, the script stops with exit code 1 and does not restart
    (same as version 2). Any reboot the iCAM install needs then happens at the next restart.

  Retry task
  The task runs a small helper, C:\ProgramData\LBE\iCAM-RegFix.ps1, at startup and every
  15 minutes as SYSTEM. Version 3: if the iCAM Workstation Control Client is not detected,
  the helper first tries to install it again (same download, MSI and checks as above, never
  restarting the PC), then re-applies the registry values. The helper removes its own task
  and files once the client is detected AND both values read back correctly. It gives up
  after 7 days or about 700 runs.
  IMPORTANT: on a Frozen Deep Freeze PC, every change (the installed client, the registry
  values, the helper, the scheduled task) is lost on reboot. This script therefore needs
  the PC to be Thawed, or in a maintenance period, when it runs and while the retry task
  is still active.

  Version notes
  - v1: rename by serial number, iCAM registry values.
  - v2: registry values in both views with read-back, iCAM detection, retry task, single
        controlled restart at the end.
  - v3: iCAM Workstation Control Client install added (CLIENT PCs only), Print Client not
        installed; detection tightened to the Workstation Control Client; retry task also
        re-tries the install; restart also happens if the MSI asked for a reboot.

  Log: C:\Windows\Temp\PostImage-Rename.log
  To add or change devices, edit the table below (Role: CLIENT, ADMIN, PUBLIC or SKIP).
#>

# ---------------------------------------------------------------------------
# Settings (safe to edit)
# ---------------------------------------------------------------------------

# 'Script' = this script restarts the PC itself (default).
# 'None'   = never restart from here; just log that a restart is needed.
$RestartMode = 'Script'

$RestartDelaySeconds   = 30     # delay passed to shutdown.exe /t
$RestartWaitMaxSeconds = 600    # wait up to about 10 minutes for installers to finish
$RestartPollSeconds    = 15     # how often to check while waiting
# If installers are still running after the wait, should we restart anyway?
# $false (default) = do not restart; log that a restart is needed. The new name then takes
# effect at the next restart. $true = restart regardless.
$RestartIfStillBusy    = $false

# How the script decides that the iCAM Workstation Control Client "looks installed": any
# program in the Windows uninstall list whose DisplayName matches one of these wildcard
# patterns. ASSUMPTION: the pattern is based on the MSI file name
# "iCAM Workstation Control Client 5.10.1.0 SSL.msi". The exact DisplayName is unconfirmed
# until it has been checked on a real PC (see Programs and Features after installing).
# Version 2 also had the broad patterns '*Cafe Client*', '*Print Client*', '*Insight Media*'
# and '*iCAM*'. They were removed because '*Print Client*' and '*iCAM*' also match the iCAM
# Print Client, which would make the script think the Workstation client is installed when
# it is not, and skip the install.
$ICamUninstallPatterns = @('*iCAM Workstation Control Client*')

# ---------------------------------------------------------------------------
# iCAM Workstation Control Client install settings (version 3)
# ---------------------------------------------------------------------------
# $true (default) = install the Workstation Control Client on CLIENT PCs if it is missing.
# $false          = never install; behave like version 2 for the install part.
$InstallICamWorkstation = $true

# Which roles get the install. ASSUMPTION: only CLIENT (library customer PCs), because that
# is the only role for which this script configures the iCAM client. ADMIN and PUBLIC PCs
# are not touched by the install.
$ICamInstallRoles = @('CLIENT')

# Taken from the customer's separate iCAM install script.
$ICamWorkDir       = 'C:\ProgramData\Faronics\iCAMDeploy'
$ICamWCUrl         = 'https://updates.imil.uk/versions/WC/WCClient5100.zip'
$ICamWCZipName     = 'WCClient5100.zip'
$ICamWCExtractName = 'WC'
$ICamWCMsiName     = 'iCAM Workstation Control Client 5.10.1.0 SSL.msi'
$ICamWCMsiLog      = Join-Path $ICamWorkDir 'WorkstationClient.log'

# The iCAM Print Client (PCClient5020.zip / "iCAM Print Client 5.0.2.0.msi" in the
# customer's old install script) is deliberately NOT installed here, because the customer
# only wants the Workstation Control Client. It is also not uninstalled.

$ICamMsiSuccessCodes   = @(0)          # installed, no reboot needed
$ICamMsiRebootCodes    = @(1641, 3010) # installed, reboot needed (handled by the final restart)
$ICamMsiBusyCode       = 1618          # another installation is already in progress
$ICamDownloadAttempts  = 3             # download tries
$ICamDownloadPauseSeconds = 30         # pause between download tries
$ICamDownloadTimeoutSeconds = 300      # per download try
$ICamMsiBusyRetries    = 10            # extra msiexec tries while another install is running (1618)
$ICamMsiBusyPauseSeconds = 30          # pause between those tries

# Retry task settings
$RegFixTaskName        = 'LBE-iCAM-RegFix'
$RegFixDir             = 'C:\ProgramData\LBE'
$RegFixScript          = Join-Path $RegFixDir 'iCAM-RegFix.ps1'
$RegFixCounter         = Join-Path $RegFixDir 'iCAM-RegFix.counter'
$RegFixIntervalMinutes = 15
$RegFixGiveUpDays      = 7
$RegFixGiveUpRuns      = 700
# Version 3: the helper may download and install, so it is allowed to run longer than the
# 10 minutes used in version 2. Overlapping runs are still prevented (IgnoreNew).
$RegFixTimeLimitMinutes = 45

$LogFile = 'C:\Windows\Temp\PostImage-Rename.log'

# Registry values to set on CLIENT PCs (path below HKLM, value name)
$ICamValues = @(
    @{ SubKey = 'SOFTWARE\Insight Media\Cafe Client';  Name = 'ServerAddress' },
    @{ SubKey = 'SOFTWARE\Insight Media\Print Client'; Name = 'Server IP' }
)

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------
# Write-Host is used (rather than Write-Output) so that functions below can return
# values without the log lines getting mixed in. In powershell.exe it still goes to stdout.
function Write-Log($Msg) {
    $line = "{0}  {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Msg
    try { Add-Content -Path $LogFile -Value $line -ErrorAction Stop } catch { }
    Write-Host $line
}

# ---------------------------------------------------------------------------
# Helper functions
# ---------------------------------------------------------------------------

# Opens HKLM in a chosen registry view. Registry64 = HKLM\SOFTWARE as seen by 64-bit
# programs. Registry32 = the same data as 32-bit programs see it, which on 64-bit Windows
# is HKLM\SOFTWARE\WOW6432Node. Using the views explicitly means the result is the same
# whether this script runs in 32-bit or 64-bit PowerShell.
function Open-HklmView([string]$View) {
    return [Microsoft.Win32.RegistryKey]::OpenBaseKey(
        [Microsoft.Win32.RegistryHive]::LocalMachine,
        [Microsoft.Win32.RegistryView]$View)
}

# Writes both iCAM values (REG_SZ) into both registry views, creating keys if missing.
function Set-ICamValues([string]$AdminHost) {
    foreach ($view in 'Registry64', 'Registry32') {
        $base = $null
        try {
            $base = Open-HklmView $view
            foreach ($v in $ICamValues) {
                try {
                    $key = $base.CreateSubKey($v.SubKey)
                    $key.SetValue($v.Name, $AdminHost, [Microsoft.Win32.RegistryValueKind]::String)
                    $key.Close()
                    Write-Log "Set [$view] HKLM\$($v.SubKey)\$($v.Name) = $AdminHost"
                } catch {
                    Write-Log "ERROR setting [$view] HKLM\$($v.SubKey)\$($v.Name): $($_.Exception.Message)"
                }
            }
        } catch {
            Write-Log "ERROR opening registry view $($view): $($_.Exception.Message)"
        } finally {
            if ($base) { $base.Close() }
        }
    }
}

# Returns $true only if all four values (2 values x 2 views) read back as $AdminHost.
function Test-ICamValues([string]$AdminHost) {
    $allGood = $true
    foreach ($view in 'Registry64', 'Registry32') {
        $base = $null
        try {
            $base = Open-HklmView $view
            foreach ($v in $ICamValues) {
                $actual = $null
                $key = $base.OpenSubKey($v.SubKey)
                if ($key) { $actual = $key.GetValue($v.Name); $key.Close() }
                if ($actual -ne $AdminHost) {
                    Write-Log "Read-back MISMATCH [$view] HKLM\$($v.SubKey)\$($v.Name): expected '$AdminHost', found '$actual'"
                    $allGood = $false
                }
            }
        } catch {
            Write-Log "ERROR reading registry view $($view): $($_.Exception.Message)"
            $allGood = $false
        } finally {
            if ($base) { $base.Close() }
        }
    }
    return $allGood
}

# Looks through the uninstall lists (64-bit and WOW6432Node) for a DisplayName matching
# $ICamUninstallPatterns. Returns the first matching name, or $null if none.
# Paths searched:
#   HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall
#   HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall
function Get-ICamClientMatch {
    foreach ($view in 'Registry64', 'Registry32') {
        $base = $null
        try {
            $base = Open-HklmView $view
            $uninst = $base.OpenSubKey('SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall')
            if (-not $uninst) { continue }
            foreach ($sub in $uninst.GetSubKeyNames()) {
                $sk = $uninst.OpenSubKey($sub)
                if (-not $sk) { continue }
                $dn = $sk.GetValue('DisplayName')
                $sk.Close()
                if (-not $dn) { continue }
                foreach ($p in $ICamUninstallPatterns) {
                    if ($dn -like $p) { return "$dn (pattern $p, $view)" }
                }
            }
        } catch {
            Write-Log "ERROR searching uninstall list in $($view): $($_.Exception.Message)"
        } finally {
            if ($base) { $base.Close() }
        }
    }
    return $null
}

# ---------------------------------------------------------------------------
# iCAM Workstation Control Client install (version 3)
# ---------------------------------------------------------------------------

# True if a Workstation Control Client entry is in the uninstall list.
function Test-ICamWorkstationInstalled {
    $m = Get-ICamClientMatch
    if ($m) { Write-Log "iCAM Workstation Control Client looks installed: $m"; return $true }
    return $false
}

# Downloads a file, retrying up to $ICamDownloadAttempts times. Returns $true on success.
function Get-ICamDownload([string]$Url, [string]$OutFile) {
    for ($i = 1; $i -le $ICamDownloadAttempts; $i++) {
        try {
            # Force TLS 1.2 (Windows PowerShell 5.1 may otherwise not offer it).
            [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
            if (Test-Path -LiteralPath $OutFile) { Remove-Item -LiteralPath $OutFile -Force -ErrorAction SilentlyContinue }
            Write-Log "Downloading $Url (attempt $i of $ICamDownloadAttempts)..."
            $ProgressPreference = 'SilentlyContinue'   # much faster downloads in Windows PowerShell 5.1
            Invoke-WebRequest -Uri $Url -OutFile $OutFile -UseBasicParsing -TimeoutSec $ICamDownloadTimeoutSeconds -ErrorAction Stop
            if ((Test-Path -LiteralPath $OutFile) -and ((Get-Item -LiteralPath $OutFile).Length -gt 0)) {
                Write-Log "Downloaded $OutFile ($((Get-Item -LiteralPath $OutFile).Length) bytes)."
                return $true
            }
            Write-Log "Download attempt $i produced no file."
        } catch {
            Write-Log "Download attempt $i failed: $($_.Exception.Message)"
        }
        if ($i -lt $ICamDownloadAttempts) {
            Write-Log "Waiting $ICamDownloadPauseSeconds seconds before the next download attempt."
            Start-Sleep -Seconds $ICamDownloadPauseSeconds
        }
    }
    return $false
}

# Removes the downloaded zip and the extracted folder.
function Remove-ICamInstallFiles([string]$ZipPath, [string]$ExtractPath) {
    foreach ($p in @($ZipPath, $ExtractPath)) {
        try {
            if ($p -and (Test-Path -LiteralPath $p)) {
                Remove-Item -LiteralPath $p -Recurse -Force -ErrorAction Stop
                Write-Log "Removed $p"
            }
        } catch {
            Write-Log "Warning: could not remove $p : $($_.Exception.Message)"
        }
    }
}

# Runs msiexec silently with /norestart. If msiexec reports 1618 (another install is in
# progress), waits and tries again. Returns the exit code.
function Invoke-ICamMsi([string]$MsiPath, [string]$MsiLog) {
    $msiArgs = '/i "{0}" /qn /norestart /L*v "{1}"' -f $MsiPath, $MsiLog
    $attempt = 0
    while ($true) {
        $attempt++
        Write-Log "Running: msiexec.exe $msiArgs"
        $p = Start-Process -FilePath 'msiexec.exe' -ArgumentList $msiArgs -Wait -PassThru -ErrorAction Stop
        $code = $p.ExitCode
        Write-Log "msiexec exit code: $code (MSI log: $MsiLog)"
        if ($code -ne $ICamMsiBusyCode) { return $code }
        if ($attempt -gt $ICamMsiBusyRetries) {
            Write-Log "msiexec is still busy (1618) after $attempt tries. Giving up for now."
            return $code
        }
        Write-Log "Another installation is in progress (1618). Trying again in $ICamMsiBusyPauseSeconds seconds."
        Start-Sleep -Seconds $ICamMsiBusyPauseSeconds
    }
}

# Installs the Workstation Control Client if it is not already installed.
# Returns a hashtable: Status = 'Disabled' | 'AlreadyInstalled' | 'Installed' |
# 'InstalledRebootNeeded' | 'Failed'; RebootNeeded = $true/$false.
# Never throws and never restarts the PC.
function Install-ICamWorkstation([string]$MsiLogPath) {
    $result = @{ Status = 'Failed'; RebootNeeded = $false }
    if (-not $InstallICamWorkstation) {
        Write-Log 'InstallICamWorkstation is off. Not installing the iCAM Workstation Control Client.'
        $result.Status = 'Disabled'
        return $result
    }
    if (Test-ICamWorkstationInstalled) {
        Write-Log 'Skipping the iCAM Workstation Control Client install because it is already installed.'
        $result.Status = 'AlreadyInstalled'
        return $result
    }
    Write-Log 'iCAM Workstation Control Client not detected. Starting the install.'

    $zipPath     = Join-Path $ICamWorkDir $ICamWCZipName
    $extractPath = Join-Path $ICamWorkDir $ICamWCExtractName
    try {
        if (-not (Test-Path -LiteralPath $ICamWorkDir)) { New-Item -Path $ICamWorkDir -ItemType Directory -Force | Out-Null }

        if (-not (Get-ICamDownload $ICamWCUrl $zipPath)) {
            Write-Log "ERROR: could not download $ICamWCUrl after $ICamDownloadAttempts attempts."
            return $result
        }

        if (Test-Path -LiteralPath $extractPath) { Remove-Item -LiteralPath $extractPath -Recurse -Force -ErrorAction SilentlyContinue }
        Write-Log "Extracting $zipPath to $extractPath"
        Expand-Archive -LiteralPath $zipPath -DestinationPath $extractPath -Force -ErrorAction Stop

        $msi = Get-ChildItem -LiteralPath $extractPath -Filter $ICamWCMsiName -Recurse -File -ErrorAction SilentlyContinue |
               Select-Object -First 1
        if (-not $msi) {
            Write-Log "ERROR: MSI '$ICamWCMsiName' was not found in $extractPath."
            return $result
        }
        Write-Log "Found MSI: $($msi.FullName)"
        Write-Log "MSI log will be written to $MsiLogPath"

        $code = Invoke-ICamMsi $msi.FullName $MsiLogPath

        if ($ICamMsiSuccessCodes -contains $code) {
            $result.Status = 'Installed'
        } elseif ($ICamMsiRebootCodes -contains $code) {
            $result.Status = 'InstalledRebootNeeded'
            $result.RebootNeeded = $true
            Write-Log "The MSI reported that a reboot is needed (exit code $code). It will be handled by the single restart at the end."
        } else {
            Write-Log "ERROR: iCAM Workstation Control Client install failed with msiexec exit code $code. See MSI log: $MsiLogPath"
            return $result
        }

        # Confirm it now appears in the uninstall list (a reboot-needed install may only
        # show up after the restart, which is logged but not treated as a failure).
        if (Test-ICamWorkstationInstalled) {
            Write-Log "iCAM Workstation Control Client install finished: $($result.Status)."
        } else {
            Write-Log "Warning: msiexec reported success (exit code $code) but the iCAM Workstation Control Client is not in the uninstall list yet. See MSI log: $MsiLogPath"
        }
        return $result
    } catch {
        Write-Log "ERROR installing the iCAM Workstation Control Client: $($_.Exception.Message)"
        return $result
    } finally {
        Remove-ICamInstallFiles $zipPath $extractPath
    }
}

# Returns a short reason if something else is busy installing or restarting, else $null.
function Get-RestartBlocker {
    # One msiexec.exe is normally just the idle Windows Installer service; more than one
    # means an install is probably running.
    $msi = @(Get-Process -Name msiexec -ErrorAction SilentlyContinue)
    if ($msi.Count -gt 1) { return "$($msi.Count) msiexec.exe processes running (an install is probably in progress)" }
    # shutdown.exe only lives briefly, but if it is running someone is scheduling or
    # aborting a restart right now.
    $sd = @(Get-Process -Name shutdown -ErrorAction SilentlyContinue)
    if ($sd.Count -gt 0) { return 'shutdown.exe is running (another restart is being scheduled)' }
    return $null
}

# Polls until nothing is blocking, or the time limit is reached. Returns $true if clear.
function Wait-ForQuietSystem {
    $deadline = (Get-Date).AddSeconds($RestartWaitMaxSeconds)
    while ($true) {
        $reason = Get-RestartBlocker
        if (-not $reason) {
            Write-Log 'No installer or restart activity detected. Safe to restart.'
            return $true
        }
        if ((Get-Date) -ge $deadline) {
            Write-Log "Gave up waiting after $RestartWaitMaxSeconds seconds. Still busy: $reason"
            return $false
        }
        Write-Log "Waiting before restart: $reason. Checking again in $RestartPollSeconds seconds."
        Start-Sleep -Seconds $RestartPollSeconds
    }
}

# Writes the helper script (with the admin hostname baked in) and registers the task.
# Returns $true if the task was registered.
function Register-ICamRegFix([string]$AdminHost) {
    # ---- helper script text (single-quoted here-string: nothing is expanded here) ----
    $template = @'
# iCAM install retry and registry re-apply helper (version 3). Written by
# Set-ComputerNameFromSerial.ps1. Runs as SYSTEM from the scheduled task. If the iCAM
# Workstation Control Client is not detected it tries to install it again (never
# restarting the PC), then re-applies the registry values. Removes itself once the client
# is detected and both registry values read back correctly, or after the give-up limit.
$AdminHost      = '%%ADMINHOST%%'
$TaskName       = '%%TASKNAME%%'
$Patterns       = @(%%PATTERNS%%)
$GiveUpDays     = %%GIVEUPDAYS%%
$GiveUpRuns     = %%GIVEUPRUNS%%
$LogFile        = '%%LOGFILE%%'
$HelperFile     = $MyInvocation.MyCommand.Path
$CounterFile    = '%%COUNTER%%'
# Version 3: iCAM Workstation Control Client install settings (baked in by the main script)
$InstallClient  = %%INSTALLCLIENT%%
$WorkDir        = '%%WORKDIR%%'
$WCUrl          = '%%WCURL%%'
$WCZipName      = '%%WCZIP%%'
$WCExtractName  = '%%WCEXTRACT%%'
$WCMsiName      = '%%WCMSINAME%%'
$WCMsiLogBase   = '%%WCMsiLog%%'
$DownloadAttempts = %%DLATTEMPTS%%
$DownloadPauseSeconds = %%DLPAUSE%%
$DownloadTimeoutSeconds = %%DLTIMEOUT%%
$MsiBusyRetries = %%BUSYRETRIES%%
$MsiBusyPauseSeconds = %%BUSYPAUSE%%
$Values = @(
    @{ SubKey = 'SOFTWARE\Insight Media\Cafe Client';  Name = 'ServerAddress' },
    @{ SubKey = 'SOFTWARE\Insight Media\Print Client'; Name = 'Server IP' }
)

function Write-Log($Msg) {
    $line = "{0}  [RegFix] {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Msg
    try { Add-Content -Path $LogFile -Value $line -ErrorAction Stop } catch { }
}

function Open-HklmView([string]$View) {
    return [Microsoft.Win32.RegistryKey]::OpenBaseKey(
        [Microsoft.Win32.RegistryHive]::LocalMachine,
        [Microsoft.Win32.RegistryView]$View)
}

function Set-Values {
    foreach ($view in 'Registry64', 'Registry32') {
        $base = $null
        try {
            $base = Open-HklmView $view
            foreach ($v in $Values) {
                try {
                    $key = $base.CreateSubKey($v.SubKey)
                    $key.SetValue($v.Name, $AdminHost, [Microsoft.Win32.RegistryValueKind]::String)
                    $key.Close()
                } catch {
                    Write-Log "ERROR setting [$view] HKLM\$($v.SubKey)\$($v.Name): $($_.Exception.Message)"
                }
            }
        } catch {
            Write-Log "ERROR opening registry view $($view): $($_.Exception.Message)"
        } finally {
            if ($base) { $base.Close() }
        }
    }
}

function Test-Values {
    $allGood = $true
    foreach ($view in 'Registry64', 'Registry32') {
        $base = $null
        try {
            $base = Open-HklmView $view
            foreach ($v in $Values) {
                $actual = $null
                $key = $base.OpenSubKey($v.SubKey)
                if ($key) { $actual = $key.GetValue($v.Name); $key.Close() }
                if ($actual -ne $AdminHost) {
                    Write-Log "Read-back mismatch [$view] HKLM\$($v.SubKey)\$($v.Name): expected '$AdminHost', found '$actual'"
                    $allGood = $false
                }
            }
        } catch {
            Write-Log "ERROR reading registry view $($view): $($_.Exception.Message)"
            $allGood = $false
        } finally {
            if ($base) { $base.Close() }
        }
    }
    return $allGood
}

function Get-ClientMatch {
    foreach ($view in 'Registry64', 'Registry32') {
        $base = $null
        try {
            $base = Open-HklmView $view
            $uninst = $base.OpenSubKey('SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall')
            if (-not $uninst) { continue }
            foreach ($sub in $uninst.GetSubKeyNames()) {
                $sk = $uninst.OpenSubKey($sub)
                if (-not $sk) { continue }
                $dn = $sk.GetValue('DisplayName')
                $sk.Close()
                if (-not $dn) { continue }
                foreach ($p in $Patterns) {
                    if ($dn -like $p) { return "$dn (pattern $p, $view)" }
                }
            }
        } catch {
            Write-Log "ERROR searching uninstall list in $($view): $($_.Exception.Message)"
        } finally {
            if ($base) { $base.Close() }
        }
    }
    return $null
}

# Version 3: download with retries. Returns $true on success.
function Get-Download([string]$Url, [string]$OutFile) {
    for ($i = 1; $i -le $DownloadAttempts; $i++) {
        try {
            [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
            if (Test-Path -LiteralPath $OutFile) { Remove-Item -LiteralPath $OutFile -Force -ErrorAction SilentlyContinue }
            Write-Log "Downloading $Url (attempt $i of $DownloadAttempts)..."
            $ProgressPreference = 'SilentlyContinue'
            Invoke-WebRequest -Uri $Url -OutFile $OutFile -UseBasicParsing -TimeoutSec $DownloadTimeoutSeconds -ErrorAction Stop
            if ((Test-Path -LiteralPath $OutFile) -and ((Get-Item -LiteralPath $OutFile).Length -gt 0)) {
                Write-Log "Downloaded $OutFile."
                return $true
            }
            Write-Log "Download attempt $i produced no file."
        } catch {
            Write-Log "Download attempt $i failed: $($_.Exception.Message)"
        }
        if ($i -lt $DownloadAttempts) { Start-Sleep -Seconds $DownloadPauseSeconds }
    }
    return $false
}

# Version 3: tries to install the iCAM Workstation Control Client. Only called when it is
# not detected in the uninstall list, so it is safe to run again. Never restarts the PC
# (msiexec /qn /norestart). Never throws.
function Install-Client([int]$RunNumber) {
    $zipPath     = Join-Path $WorkDir $WCZipName
    $extractPath = Join-Path $WorkDir $WCExtractName
    $msiLog      = $WCMsiLogBase -replace '\.log$', ("-RegFix-run{0}.log" -f $RunNumber)
    try {
        if (-not (Test-Path -LiteralPath $WorkDir)) { New-Item -Path $WorkDir -ItemType Directory -Force | Out-Null }
        if (-not (Get-Download $WCUrl $zipPath)) {
            Write-Log "ERROR: could not download $WCUrl."
            return
        }
        if (Test-Path -LiteralPath $extractPath) { Remove-Item -LiteralPath $extractPath -Recurse -Force -ErrorAction SilentlyContinue }
        Expand-Archive -LiteralPath $zipPath -DestinationPath $extractPath -Force -ErrorAction Stop
        $msi = Get-ChildItem -LiteralPath $extractPath -Filter $WCMsiName -Recurse -File -ErrorAction SilentlyContinue | Select-Object -First 1
        if (-not $msi) {
            Write-Log "ERROR: MSI '$WCMsiName' was not found in $extractPath."
            return
        }
        $msiArgs = '/i "{0}" /qn /norestart /L*v "{1}"' -f $msi.FullName, $msiLog
        $attempt = 0
        while ($true) {
            $attempt++
            Write-Log "Running: msiexec.exe $msiArgs"
            $p = Start-Process -FilePath 'msiexec.exe' -ArgumentList $msiArgs -Wait -PassThru -ErrorAction Stop
            $code = $p.ExitCode
            Write-Log "msiexec exit code: $code (MSI log: $msiLog)"
            if ($code -ne 1618 -or $attempt -gt $MsiBusyRetries) { break }
            Write-Log "Another installation is in progress (1618). Trying again in $MsiBusyPauseSeconds seconds."
            Start-Sleep -Seconds $MsiBusyPauseSeconds
        }
        if ($code -eq 0) {
            Write-Log 'iCAM Workstation Control Client installed.'
        } elseif ($code -eq 1641 -or $code -eq 3010) {
            Write-Log "iCAM Workstation Control Client installed; the MSI asked for a reboot (exit code $code). Not restarting from the retry task; it takes effect at the next restart."
        } else {
            Write-Log "ERROR: iCAM Workstation Control Client install failed with msiexec exit code $code. See MSI log: $msiLog"
        }
    } catch {
        Write-Log "ERROR installing the iCAM Workstation Control Client: $($_.Exception.Message)"
    } finally {
        foreach ($f in @($zipPath, $extractPath)) {
            try { if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Recurse -Force -ErrorAction Stop } } catch { Write-Log "Warning: could not remove $f : $($_.Exception.Message)" }
        }
    }
}

# Removes the scheduled task(s), the counter file and this helper.
function Remove-Self([string]$Why) {
    Write-Log "Removing scheduled task, counter file and helper. Reason: $Why"
    try { Remove-Item -Path $CounterFile -Force -ErrorAction Stop } catch { Write-Log "Could not remove counter file: $($_.Exception.Message)" }
    $removed = $false
    try {
        Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction Stop
        $removed = $true
    } catch {
        Write-Log "Unregister-ScheduledTask failed ($($_.Exception.Message)); trying schtasks.exe."
    }
    if (-not $removed) { & schtasks.exe /Delete /TN $TaskName /F 2>&1 | Out-Null }
    # Fallback registration (schtasks.exe) uses a second task for the startup trigger.
    & schtasks.exe /Delete /TN ($TaskName + '-Startup') /F 2>&1 | Out-Null
    try { Remove-Item -Path $HelperFile -Force -ErrorAction Stop } catch { Write-Log "Could not remove helper file: $($_.Exception.Message)" }
}

# ----- main -----
Write-Log "Run started. Admin host: $AdminHost"

# Counter file: line 1 = first run (UTC, round-trip format), line 2 = number of runs so far.
$first = (Get-Date).ToUniversalTime()
$runs  = 0
try {
    if (Test-Path -LiteralPath $CounterFile) {
        $lines = @(Get-Content -LiteralPath $CounterFile -ErrorAction Stop)
        if ($lines.Count -ge 2) {
            $first = [DateTime]::Parse($lines[0], [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind)
            $runs  = [int]$lines[1]
        }
    }
} catch {
    Write-Log "Could not read counter file, starting the count again: $($_.Exception.Message)"
}
$runs++
try {
    Set-Content -LiteralPath $CounterFile -Value @($first.ToString('o'), $runs) -Encoding ASCII -ErrorAction Stop
} catch {
    Write-Log "Could not write counter file: $($_.Exception.Message)"
}
$ageDays = ((Get-Date).ToUniversalTime() - $first).TotalDays
Write-Log ("Run {0}, first run {1} UTC ({2:N1} days ago)." -f $runs, $first.ToString('yyyy-MM-dd HH:mm'), $ageDays)

if ($ageDays -gt $GiveUpDays -or $runs -gt $GiveUpRuns) {
    Write-Log "Give-up limit reached ($GiveUpDays days or $GiveUpRuns runs). The iCAM client was not detected with correct values in time."
    Remove-Self 'give-up limit reached'
    exit 0
}

# Version 3: re-try the install first if the client is missing.
if ($InstallClient) {
    if (Get-ClientMatch) {
        Write-Log 'iCAM Workstation Control Client already installed. No install needed.'
    } else {
        Write-Log 'iCAM Workstation Control Client not detected. Trying the install again.'
        Install-Client $runs
    }
} else {
    Write-Log 'Install retry is off for this PC.'
}

Set-Values
$valuesOk = Test-Values
$client   = Get-ClientMatch

if ($client) { Write-Log "iCAM Workstation Control Client detected: $client" } else { Write-Log 'iCAM Workstation Control Client not detected yet.' }
if ($valuesOk) { Write-Log 'Both values read back correctly in both registry views.' } else { Write-Log 'Values did not read back correctly.' }

if ($client -and $valuesOk) {
    Remove-Self 'client detected and values correct'
} else {
    Write-Log 'Will try again on the next run.'
}
exit 0
'@

    # ---- fill in the placeholders ----
    $patternText = ($ICamUninstallPatterns | ForEach-Object { "'" + ($_ -replace "'", "''") + "'" }) -join ', '
    $text = $template
    $text = $text.Replace('%%ADMINHOST%%',  $AdminHost)
    $text = $text.Replace('%%TASKNAME%%',   $RegFixTaskName)
    $text = $text.Replace('%%PATTERNS%%',   $patternText)
    $text = $text.Replace('%%GIVEUPDAYS%%', [string]$RegFixGiveUpDays)
    $text = $text.Replace('%%GIVEUPRUNS%%', [string]$RegFixGiveUpRuns)
    $text = $text.Replace('%%LOGFILE%%',    $LogFile)
    $text = $text.Replace('%%COUNTER%%',    $RegFixCounter)
    $text = $text.Replace('%%INSTALLCLIENT%%', $(if ($InstallForThisPc) { '$true' } else { '$false' }))
    $text = $text.Replace('%%WORKDIR%%',     $ICamWorkDir)
    $text = $text.Replace('%%WCURL%%',       $ICamWCUrl)
    $text = $text.Replace('%%WCZIP%%',       $ICamWCZipName)
    $text = $text.Replace('%%WCEXTRACT%%',   $ICamWCExtractName)
    $text = $text.Replace('%%WCMSINAME%%',   $ICamWCMsiName)
    $text = $text.Replace('%%WCMsiLog%%',    $ICamWCMsiLog)
    $text = $text.Replace('%%DLATTEMPTS%%',  [string]$ICamDownloadAttempts)
    $text = $text.Replace('%%DLPAUSE%%',     [string]$ICamDownloadPauseSeconds)
    $text = $text.Replace('%%DLTIMEOUT%%',   [string]$ICamDownloadTimeoutSeconds)
    $text = $text.Replace('%%BUSYRETRIES%%', [string]$ICamMsiBusyRetries)
    $text = $text.Replace('%%BUSYPAUSE%%',   [string]$ICamMsiBusyPauseSeconds)

    try {
        if (-not (Test-Path -LiteralPath $RegFixDir)) { New-Item -Path $RegFixDir -ItemType Directory -Force | Out-Null }
        Set-Content -LiteralPath $RegFixScript -Value $text -Encoding ASCII -ErrorAction Stop
        # Fresh counter: first run = now, 0 runs so far.
        Set-Content -LiteralPath $RegFixCounter -Value @((Get-Date).ToUniversalTime().ToString('o'), 0) -Encoding ASCII -ErrorAction Stop
        Write-Log "Wrote retry helper $RegFixScript"
    } catch {
        Write-Log "ERROR writing retry helper: $($_.Exception.Message). Retry task NOT registered."
        return $false
    }

    # ---- register the task (preferred method) ----
    $psArgs = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}"' -f $RegFixScript
    try {
        $action   = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $psArgs
        $atStart  = New-ScheduledTaskTrigger -AtStartup
        # Repeat every 15 minutes. The duration is one day longer than the give-up limit.
        $repeatParams = @{
            Once               = $true
            At                 = (Get-Date).AddMinutes(2)
            RepetitionInterval = (New-TimeSpan -Minutes $RegFixIntervalMinutes)
            RepetitionDuration = (New-TimeSpan -Days ($RegFixGiveUpDays + 1))
        }
        $repeat   = New-ScheduledTaskTrigger @repeatParams
        $principal = New-ScheduledTaskPrincipal -UserId 'SYSTEM' -LogonType ServiceAccount -RunLevel Highest
        $settingsParams = @{
            StartWhenAvailable         = $true
            AllowStartIfOnBatteries    = $true
            DontStopIfGoingOnBatteries = $true
            MultipleInstances          = 'IgnoreNew'
            ExecutionTimeLimit         = (New-TimeSpan -Minutes $RegFixTimeLimitMinutes)
        }
        $settings = New-ScheduledTaskSettingsSet @settingsParams
        $registerParams = @{
            TaskName    = $RegFixTaskName
            Action      = $action
            Trigger     = @($atStart, $repeat)
            Principal   = $principal
            Settings    = $settings
            Description = 'Re-tries the iCAM Workstation Control Client install if needed and re-applies the iCAM server registry values until the client is installed.'
            Force       = $true
            ErrorAction = 'Stop'
        }
        Register-ScheduledTask @registerParams | Out-Null
        Write-Log "Registered scheduled task $RegFixTaskName (at startup and every $RegFixIntervalMinutes minutes) with Register-ScheduledTask."
        return $true
    } catch {
        Write-Log "Register-ScheduledTask failed: $($_.Exception.Message). Trying schtasks.exe."
    }

    # ---- fallback: schtasks.exe ----
    # schtasks.exe cannot put two triggers on one task, so this uses two tasks:
    # the main one repeating every 15 minutes, plus <name>-Startup for the startup run.
    # (The helper removes both.) The path must not contain spaces here.
    $tr = 'powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File ' + $RegFixScript
    $null = & schtasks.exe /Create /TN $RegFixTaskName /TR $tr /SC MINUTE /MO $RegFixIntervalMinutes /RU SYSTEM /RL HIGHEST /F 2>&1
    if ($LASTEXITCODE -ne 0) {
        Write-Log "ERROR: schtasks.exe could not create $RegFixTaskName (exit code $LASTEXITCODE). No retry task is in place."
        return $false
    }
    Write-Log "Registered scheduled task $RegFixTaskName (every $RegFixIntervalMinutes minutes) with schtasks.exe."
    $null = & schtasks.exe /Create /TN ($RegFixTaskName + '-Startup') /TR $tr /SC ONSTART /RU SYSTEM /RL HIGHEST /F 2>&1
    if ($LASTEXITCODE -eq 0) {
        Write-Log "Registered startup task $RegFixTaskName-Startup with schtasks.exe."
    } else {
        Write-Log "Warning: could not create the startup task (exit code $LASTEXITCODE). The 15-minute task still covers it."
    }
    return $true
}

# ---------------------------------------------------------------------------
# Device table
# ---------------------------------------------------------------------------
$DeviceTable = @'
Serial,Name,Role,Location
GM1B9L5X,LBE-WV-L279-201,ADMIN,ENFIELD TOWN - GROUND FLOOR
GM1B9L60,LBE-WV-L279-001,CLIENT,ENFIELD TOWN - GROUND FLOOR
GM1B9L61,LBE-WV-L279-002,CLIENT,ENFIELD TOWN - GROUND FLOOR
GM1B9L6F,LBE-WV-L279-003,CLIENT,ENFIELD TOWN - GROUND FLOOR
GM1B9L6H,LBE-WV-L279-004,CLIENT,ENFIELD TOWN - GROUND FLOOR
GM1B9L6V,LBE-WV-L279-005,CLIENT,ENFIELD TOWN - GROUND FLOOR
GM1B9L70,LBE-WV-L279-006,CLIENT,ENFIELD TOWN - GROUND FLOOR
GM1B9L71,LBE-WV-L279-007,CLIENT,ENFIELD TOWN - GROUND FLOOR
GM1B9L77,LBE-WV-L279-008,CLIENT,ENFIELD TOWN - GROUND FLOOR
GM1B9L7G,LBE-WV-L279-009,CLIENT,ENFIELD TOWN - GROUND FLOOR
GM1B9LA5,LBE-DT-000261,PUBLIC,Enfield Town - Ground floor Community Hub
GM1B9LA6,LBE-DT-000247,PUBLIC,Enfield Town - Ground floor Community Hub
GM1B9L7S,LBE-WV-L280-201,ADMIN,ENFIELD TOWN FIRST FLOOR
GM1B9L8B,LBE-WV-L280-001,CLIENT,ENFIELD TOWN FIRST FLOOR
GM1B9L8V,LBE-WV-L280-002,CLIENT,ENFIELD TOWN FIRST FLOOR
GM1B9L97,LBE-WV-L280-003,CLIENT,ENFIELD TOWN FIRST FLOOR
GM1B9L9D,LBE-WV-L280-004,CLIENT,ENFIELD TOWN FIRST FLOOR
GM1B9L9E,LBE-WV-L280-005,CLIENT,ENFIELD TOWN FIRST FLOOR
GM1B9L9M,LBE-WV-L280-006,CLIENT,ENFIELD TOWN FIRST FLOOR
GM1B9L9S,LBE-WV-L280-007,CLIENT,ENFIELD TOWN FIRST FLOOR
GM1B9L9Z,LBE-WV-L280-008,CLIENT,ENFIELD TOWN FIRST FLOOR
GM1B9LA3,LBE-WV-L280-009,CLIENT,ENFIELD TOWN FIRST FLOOR
GM1B9LA4,LBE-WV-L280-010,CLIENT,ENFIELD TOWN FIRST FLOOR
GM1B9L7F,LBE-WV-L280-011,CLIENT,ENFIELD TOWN FIRST FLOOR
GM1B9L9K,LBE-WV-L278-201,ADMIN,Oakwood
GM1B9L63,LBE-WV-L278-001,CLIENT,Oakwood
GM1B9L5R,LBE-WV-L278-002,CLIENT,Oakwood
GM1B9L5S,LBE-WV-L278-003,CLIENT,Oakwood
GM1B9L5W,LBE-WV-L278-004,CLIENT,Oakwood
GM1B9L5Z,LBE-WV-L278-005,CLIENT,Oakwood
GM1B9L64,LBE-WV-L296-201,ADMIN,Palmers Green - Ground Floor
GM1B9L65,LBE-WV-L296-001,CLIENT,Palmers Green - Ground Floor
GM1B9L66,LBE-WV-L296-002,CLIENT,Palmers Green - Ground Floor
GM1B9L67,LBE-WV-L296-003,CLIENT,Palmers Green - Ground Floor
GM1B9L68,LBE-WV-L296-004,CLIENT,Palmers Green - Ground Floor
GM1B9L6A,LBE-WV-L297-201,ADMIN,Palmers Green -  First Floor
GM1B9L6B,LBE-WV-L297-001,CLIENT,Palmers Green -  First Floor
GM1B9L6C,LBE-WV-L297-002,CLIENT,Palmers Green -  First Floor
GM1B9L6D,LBE-WV-L297-003,CLIENT,Palmers Green -  First Floor
GM1B9L6E,LBE-WV-L297-004,CLIENT,Palmers Green -  First Floor
GM1B9L6G,LBE-WV-L297-005,CLIENT,Palmers Green -  First Floor
GM1B9L6J,LBE-WV-L297-006,CLIENT,Palmers Green -  First Floor
GM1B9L6K,LBE-WV-L297-007,CLIENT,Palmers Green -  First Floor
GM1B9L6Z,LBE-WV-L297-008,CLIENT,Palmers Green -  First Floor
GM1B9L72,LBE-WV-L297-009,CLIENT,Palmers Green -  First Floor
GM1B9L74,LBE-WV-L297-010,CLIENT,Palmers Green -  First Floor
GM1B9L75,LBE-WV-L297-011,CLIENT,Palmers Green -  First Floor
GM1B9L7D,LBE-WV-L297-012,CLIENT,Palmers Green -  First Floor
GM1B9L7N,LBE-WV-L272-201,ADMIN,RIDGE AVENUE
GM1B9L7P,LBE-WV-L272-001,CLIENT,RIDGE AVENUE
GM1B9L7Q,LBE-WV-L272-002,CLIENT,RIDGE AVENUE
GM1B9L7W,LBE-WV-L272-003,CLIENT,RIDGE AVENUE
GM1B9L7Y,LBE-WV-L272-004,CLIENT,RIDGE AVENUE
GM1B9L7Z,LBE-WV-L272-005,CLIENT,RIDGE AVENUE
GM1B9L80,LBE-WV-L272-006,CLIENT,RIDGE AVENUE
GM1B9L81,LBE-WV-L272-007,CLIENT,RIDGE AVENUE
GM1B9L82,LBE-WV-L272-008,CLIENT,RIDGE AVENUE
GM1B9L83,LBE-WV-L272-009,CLIENT,RIDGE AVENUE
GM1B9L84,LBE-WV-L272-010,CLIENT,RIDGE AVENUE
GM1B9L85,LBE-WV-L272-011,CLIENT,RIDGE AVENUE
GM1B9L86,LBE-WV-L282-201,ADMIN,FORE STREET
GM1B9L87,LBE-WV-L282-001,CLIENT,FORE STREET
GM1B9L88,LBE-WV-L282-002,CLIENT,FORE STREET
GM1B9L89,LBE-WV-L282-003,CLIENT,FORE STREET
GM1B9L8A,LBE-WV-L282-004,CLIENT,FORE STREET
GM1B9L8C,LBE-WV-L282-005,CLIENT,FORE STREET
GM1B9L8D,LBE-WV-L282-006,CLIENT,FORE STREET
GM1B9L8E,LBE-WV-L282-007,CLIENT,FORE STREET
GM1B9L8F,LBE-WV-L282-008,CLIENT,FORE STREET
GM1B9L8G,LBE-WV-L282-009,CLIENT,FORE STREET
GM1B9L8H,LBE-WV-L282-010,CLIENT,FORE STREET
GM1B9L8K,LBE-WV-L282-011,CLIENT,FORE STREET
GM1B9L8L,LBE-WV-L282-012,CLIENT,FORE STREET
GM1B9L8M,LBE-WV-L287-201,ADMIN,Millfield
GM1B9L8N,LBE-WV-L287-001,CLIENT,Millfield
GM1B9L8P,LBE-WV-L287-002,CLIENT,Millfield
GM1B9L8R,LBE-WV-L273-201,ADMIN,Ordnance Unit Centre - Ground Floor
GM1B9L8Y,LBE-WV-L273-001,CLIENT,Ordnance Unit Centre - Ground Floor
GM1B9L8Z,LBE-WV-L273-002,CLIENT,Ordnance Unit Centre - Ground Floor
GM1B9L90,LBE-WV-L273-003,CLIENT,Ordnance Unit Centre - Ground Floor
GM1B9L91,LBE-WV-L273-004,CLIENT,Ordnance Unit Centre - Ground Floor
GM1B9L92,LBE-WV-L273-005,CLIENT,Ordnance Unit Centre - Ground Floor
GM1B9L93,LBE-WV-L273-006,CLIENT,Ordnance Unit Centre - Ground Floor
GM1B9L94,LBE-WV-L273-007,CLIENT,Ordnance Unit Centre - Ground Floor
GM1B9L95,LBE-WV-L273-008,CLIENT,Ordnance Unit Centre - Ground Floor
GM1B9L96,LBE-WV-L273-009,CLIENT,Ordnance Unit Centre - Ground Floor
GM1B9L9C,LBE-WV-L273-010,CLIENT,Ordnance Unit Centre - Ground Floor
GM1B9L9N,LBE-WV-L292-201,ADMIN,Ordnance Unit Centre - First Floor
GM1B9L9P,LBE-WV-L292-001,CLIENT,Ordnance Unit Centre - First Floor
GM1B9L9Q,LBE-WV-L292-002,CLIENT,Ordnance Unit Centre - First Floor
GM1B9L9V,LBE-WV-L292-003,CLIENT,Ordnance Unit Centre - First Floor
GM1B9L9W,LBE-WV-L292-004,CLIENT,Ordnance Unit Centre - First Floor
GM1B9LA0,LBE-WV-L292-005,CLIENT,Ordnance Unit Centre - First Floor
GM1B9LA2,LBE-WV-L292-006,CLIENT,Ordnance Unit Centre - First Floor
GM1AZHY3,LBE-WV-L292-007,CLIENT,Ordnance Unit Centre - First Floor
GM1B9L7X,LBE-WV-L292-008,CLIENT,Ordnance Unit Centre - First Floor
GM1B9L7L,LBE-WV-L274-201,ADMIN,Ponders End
GM1AZHY4,LBE-WV-L274-001,CLIENT,Ponders End
GM1B9L5Q,LBE-WV-L274-002,CLIENT,Ponders End
GM1B9L5T,LBE-WV-L274-003,CLIENT,Ponders End
GM1B9L69,LBE-WV-L274-004,CLIENT,Ponders End
GM1B9L6M,LBE-WV-L274-005,CLIENT,Ponders End
GM1B9L6N,LBE-WV-L274-006,CLIENT,Ponders End
GM1B9L6Q,LBE-WV-L274-007,CLIENT,Ponders End
GM1B9L6R,LBE-WV-L294-201,ADMIN,Edmonton Library - Ground Floor
GM1B9L6T,LBE-WV-L294-001,CLIENT,Edmonton Library - Ground Floor
GM1B9L6W,LBE-WV-L294-002,CLIENT,Edmonton Library - Ground Floor
GM1B9L6X,LBE-WV-L294-003,CLIENT,Edmonton Library - Ground Floor
GM1B9L73,LBE-WV-L294-004,CLIENT,Edmonton Library - Ground Floor
GM1B9L76,LBE-WV-L294-005,CLIENT,Edmonton Library - Ground Floor
GM1B9L79,LBE-WV-L294-006,CLIENT,Edmonton Library - Ground Floor
GM1B9L7V,LBE-WV-L294-007,CLIENT,Edmonton Library - Ground Floor
GM1B9L8T,LBE-WV-L294-008,CLIENT,Edmonton Library - Ground Floor
GM1B9L9F,LBE-WV-L294-009,CLIENT,Edmonton Library - Ground Floor
GM1B9L9G,LBE-WV-L294-010,CLIENT,Edmonton Library - Ground Floor
GM1B9L9H,LBE-WV-L294-011,CLIENT,Edmonton Library - Ground Floor
GM1B9L9J,LBE-WV-L294-012,CLIENT,Edmonton Library - Ground Floor
GM1B9L9L,LBE-WV-L294-013,CLIENT,Edmonton Library - Ground Floor
GM1B9L9Y,LBE-WV-L294-014,CLIENT,Edmonton Library - Ground Floor
GM1B9LA1,LBE-WV-L294-015,CLIENT,Edmonton Library - Ground Floor
GM1EWS76,LBE-WV-L294-016,CLIENT,Edmonton Library - Ground Floor
GM1EWS72,LBE-WV-L294-017,CLIENT,Edmonton Library - Ground Floor
GM1EWSCF,LBE-WV-L294-018,CLIENT,Edmonton Library - Ground Floor
GM1EWSCS,LBE-WV-L294-019,CLIENT,Edmonton Library - Ground Floor
GM1EWS7L,LBE-WV-L294-020,CLIENT,Edmonton Library - Ground Floor
GM1EWS74,LBE-WV-L294-021,CLIENT,Edmonton Library - Ground Floor
GM1EWS7Y,LBE-WV-L294-022,CLIENT,Edmonton Library - Ground Floor
GM1EWS63,LBE-WV-L294-023,CLIENT,Edmonton Library - Ground Floor
GM1EWS8F,LBE-WV-L294-024,CLIENT,Edmonton Library - Ground Floor
GM1EWS6T,LBE-WV-L294-025,CLIENT,Edmonton Library - Ground Floor
GM1EWSCE,LBE-WV-L294-026,CLIENT,Edmonton Library - Ground Floor
GM1EWS7K,LBE-WV-L294-027,CLIENT,Edmonton Library - Ground Floor
GM1EWS6M,LBE-WV-L294-028,CLIENT,Edmonton Library - Ground Floor
GM1EWSC1,LBE-WV-L294-029,CLIENT,Edmonton Library - Ground Floor
GM1EWS6F,LBE-WV-L294-030,CLIENT,Edmonton Library - Ground Floor
GM1EWS8R,LBE-WV-L294-031,CLIENT,Edmonton Library - Ground Floor
GM1EWS93,LBE-WV-L294-032,CLIENT,Edmonton Library - Ground Floor
GM1EWS82,LBE-WV-L294-033,CLIENT,Edmonton Library - Ground Floor
GM1EWS8L,LBE-WV-L294-034,CLIENT,Edmonton Library - Ground Floor
GM1EWS5H,LBE-WV-L294-035,CLIENT,Edmonton Library - Ground Floor
GM1EWS5Z,LBE-WV-L294-036,CLIENT,Edmonton Library - Ground Floor
GM1EWS7H,TBC,SKIP,Edmonton Library - Ground Floor - Community Hub
GM1EWS7B,TBC,SKIP,Edmonton Library - Ground Floor - Community Hub
GM1EWS6H,TBC,SKIP,Edmonton Library - Ground Floor - Community Hub
GM1EWS99,TBC,SKIP,Edmonton Library - Ground Floor - Community Hub
GM1B9L7K,TBC,SKIP,Edmonton Library - Ground Floor - Community Hub
GM1B9L7J,TBC,SKIP,Edmonton Library - Ground Floor - Community Hub
GM1B9L6L,LBE-WV-L295-201,ADMIN,Edmonton Library - First Floor
GM1B9L7E,LBE-WV-L295-001,CLIENT,Edmonton Library - First Floor
GM1B9L7H,LBE-WV-L295-002,CLIENT,Edmonton Library - First Floor
TBC,LBE-WV-L295-003,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-004,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-005,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-006,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-007,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-008,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-009,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-010,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-011,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-012,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-013,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-014,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-015,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-016,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-017,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-018,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-019,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-020,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-021,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-022,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-023,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-024,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-025,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-026,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-027,SKIP,Edmonton Library - First Floor
TBC,LBE-WV-L295-028,SKIP,Edmonton Library - First Floor
'@ | ConvertFrom-Csv

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
Write-Log '===== Script started (v3) ====='

if ($RestartMode -ne 'Script' -and $RestartMode -ne 'None') {
    Write-Log "Unknown RestartMode '$RestartMode'. Using 'Script'."
    $RestartMode = 'Script'
}
Write-Log "Restart mode: $RestartMode"

# 1. Serial number
$Serial = (Get-CimInstance -ClassName Win32_BIOS).SerialNumber
if ($Serial) { $Serial = $Serial.Trim() }
Write-Log "BIOS serial number: $Serial"

$Device = $DeviceTable | Where-Object { $_.Serial -eq $Serial } | Select-Object -First 1
if (-not $Device) {
    Write-Log "Serial $Serial is not in the table. No changes made. No restart."
    exit 0
}
if ($Device.Role -eq 'SKIP' -or $Device.Name -eq 'TBC') {
    Write-Log "Serial $Serial has no computer name yet (TBC). No changes made. No restart."
    exit 0
}

$NewName = $Device.Name.Trim()
Write-Log "Matched: Name=$NewName Role=$($Device.Role) Location=$($Device.Location)"

# 2. iCAM Workstation Control Client install (version 3) - no restart happens in this step
$InstallRebootNeeded = $false
$InstallFailed       = $false
$InstallForThisPc    = $false
if (($ICamInstallRoles -contains $Device.Role) -and $InstallICamWorkstation) {
    $InstallForThisPc = $true
    Write-Log "Role is $($Device.Role): checking the iCAM Workstation Control Client install."
    $InstallResult = Install-ICamWorkstation $ICamWCMsiLog
    Write-Log "iCAM Workstation Control Client install result: $($InstallResult.Status)"
    if ($InstallResult.RebootNeeded) { $InstallRebootNeeded = $true }
    if ($InstallResult.Status -eq 'Failed') {
        $InstallFailed = $true
        Write-Log 'The install failed. Carrying on with the registry settings and the rename; the retry task will try the install again.'
    }
} else {
    Write-Log "Role is $($Device.Role): iCAM Workstation Control Client not installed by this script."
}

# 3. iCAM registry settings (library customer PCs only) - no restart happens in this step
if ($Device.Role -eq 'CLIENT') {
    if ($NewName -match '^(LBE-WV-L\d{3})-') {
        $AdminHost = "$($Matches[1])-201"
        Write-Log "Site admin PC: $AdminHost"

        Set-ICamValues $AdminHost
        $ValuesOk    = Test-ICamValues $AdminHost
        $ClientMatch = Get-ICamClientMatch

        if ($ClientMatch) { Write-Log "iCAM Workstation Control Client looks installed: $ClientMatch" }
        else { Write-Log 'iCAM Workstation Control Client was NOT detected in the uninstall lists.' }
        if ($ValuesOk) { Write-Log 'Both registry values read back correctly in both registry views.' }
        else { Write-Log 'Registry values did NOT read back correctly.' }

        # 4. Schedule the retry if the client is missing, the install failed, or the values
        #    are not right. The retry task re-tries the install if the client is missing.
        if ((-not $ClientMatch) -or (-not $ValuesOk) -or $InstallFailed) {
            Write-Log "Scheduling the retry task $RegFixTaskName so the install is re-tried (if needed) and the values are re-applied later."
            if (Register-ICamRegFix $AdminHost) {
                Write-Log 'Retry task is in place. It removes itself once the client is detected and the values are correct.'
            } else {
                Write-Log 'WARNING: the retry task could not be set up. The iCAM values may need applying by hand.'
            }
        } else {
            Write-Log 'iCAM Workstation Control Client detected and values correct. No retry task needed.'
        }
    } else {
        Write-Log "Could not work out the site code from $NewName. Registry not changed."
    }
} else {
    Write-Log "Role is $($Device.Role): iCAM registry settings not applied, no retry task."
}

# 5. Rename
$RenameDone = $false
if ($env:COMPUTERNAME -ieq $NewName) {
    Write-Log "Computer is already named $NewName. No rename needed."
} else {
    try {
        Rename-Computer -NewName $NewName -Force -ErrorAction Stop
        $RenameDone = $true
        Write-Log "Renamed $env:COMPUTERNAME to $NewName. A restart is needed for the new name to take effect."
    } catch {
        Write-Log "ERROR renaming computer: $($_.Exception.Message). No restart."
        if ($InstallRebootNeeded) { Write-Log 'Note: the iCAM install asked for a reboot. That happens at the next restart.' }
        exit 1
    }
}

# 6. Restart - the very last step, once, if the rename actually happened OR the iCAM
#    install reported that a reboot is needed (MSI exit code 1641 or 3010)
$RestartReasons = @()
if ($RenameDone) { $RestartReasons += 'the computer was renamed' }
if ($InstallRebootNeeded) { $RestartReasons += 'the iCAM Workstation Control Client install asked for a reboot' }
if ($RestartReasons.Count -eq 0) {
    Write-Log 'Nothing changed the computer name and the iCAM install did not ask for a reboot, so no restart is needed.'
    Write-Log '===== Script finished ====='
    exit 0
}

if ($RestartMode -eq 'None') {
    Write-Log "RestartMode is 'None'. Not restarting. A restart is still needed ($($RestartReasons -join '; ')); leave it to Deep Freeze Cloud or an administrator."
    Write-Log '===== Script finished ====='
    exit 0
}

Write-Log "Checking that no installers or other restarts are in progress (up to $RestartWaitMaxSeconds seconds)."
$Quiet = Wait-ForQuietSystem
if ((-not $Quiet) -and (-not $RestartIfStillBusy)) {
    Write-Log "Not restarting because the system is still busy. A restart is still needed ($($RestartReasons -join '; ')); leave it to Deep Freeze Cloud or an administrator."
    Write-Log '===== Script finished ====='
    exit 0
}
if (-not $Quiet) { Write-Log 'RestartIfStillBusy is on, so restarting anyway.' }

Write-Log "Restart needed because: $($RestartReasons -join '; ')."
$ShutdownOutput = & shutdown.exe /r /t $RestartDelaySeconds /c "Post-imaging: applying new computer name / iCAM install" 2>&1
$ShutdownCode = $LASTEXITCODE
if ($ShutdownCode -eq 0) {
    Write-Log "Restart scheduled in $RestartDelaySeconds seconds."
} elseif ($ShutdownCode -eq 1190) {
    Write-Log 'A restart or shutdown was already scheduled by something else (shutdown.exe error 1190). Not scheduling a second one.'
} else {
    Write-Log "shutdown.exe returned error $ShutdownCode ($ShutdownOutput). No restart was scheduled; a restart is still needed."
}
Write-Log '===== Script finished ====='
exit 0
