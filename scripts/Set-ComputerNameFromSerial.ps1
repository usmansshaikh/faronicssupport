<#
  Post-imaging all-in-one: Office 2024 LTSC, iCAM Workstation Control Client, Print In City,
  iCAM registry values, rename by serial number, ONE restart  (version 4)
  Run as ONE Deep Freeze Cloud post-imaging task (runs as SYSTEM, no domain credentials,
  no network share, no net use).

  What it does, in this order
  1. Preflight: reads the BIOS serial number, looks it up in the table below (role), finds
     the installers on the imaging USB drive, checks free disk space and waits for any
     other msiexec install to finish.
  2. Office LTSC Professional Plus 2024 (MAK): setup.exe /configure from the USB, then
     activation and licence status through OSPP.VBS.
  3. iCAM Workstation Control Client (CLIENT PCs only): from the USB if it is there,
     otherwise from the internet (the v3 download). The Print Client is NOT installed.
  4. Print In City: pic_driver_v303.exe /S from the USB.
  5. iCAM registry values (CLIENT PCs only), both registry views, read back.
  6. Verification of everything above (logged).
  7. If anything is missing or failed, registers the retry task LBE-iCAM-RegFix (see "Retry
     task").
  8. Renames the PC.
  9. Restarts ONCE, at the very end, if the rename ran OR any installer reported that a
     reboot is needed (exit code 1641 or 3010). Before restarting it waits (up to about
     10 minutes) for other installers to finish.

  Why this order (my reasoning, not a product requirement)
  - Office is the biggest and slowest job and needs the USB, so it runs first while the USB
    is certainly in. iCAM comes next (it can fall back to the internet). Print In City is
    last of the installers. One failing component never stops the others.
  - The registry values go after the iCAM install, because the iCAM client may create or
    overwrite its own keys when it installs.
  - The rename and the single restart are always last, so nothing restarts the PC while an
    installer is still working.

  Where the installers come from (the imaging USB drive)
  - <USB>\Deepfreeze\Office2024LTSC\setup.exe and configuration.xml
  - <USB>\Deepfreeze\iCAMWorkstation\WCClient5100.zip  (or the MSI itself)  [optional]
  - <USB>\Deepfreeze\PrintInCity\pic_driver_v303.exe
  - E:\Deepfreeze is used if it exists. If not, every local or removable drive (not the
    system drive, not network drives) is scanned for a \Deepfreeze folder that contains at
    least one of the expected subfolders. Set $UsbRootOverride to force a path.
  - iCAM falls back to the internet download if it is not on the USB. Office and Print In
    City have no fallback: without the USB they fail and the retry task tries again later
    if the USB is in.

  IMPORTANT - before using this version
  - REMOVE the old Deep Freeze Cloud post-imaging tasks for Office, Print In City and iCAM
    (including the old network-share wrapper tasks that took a DOMAIN\user and password).
    Otherwise everything is installed twice (and the iCAM Print Client gets installed).
  - The PC must be THAWED (or in a maintenance period) when this runs. On a Frozen Deep
    Freeze PC every change is lost on restart.
  - The imaging USB drive must be inserted when the task runs. (If it is not, the retry
    task picks Office and Print In City up later, but only when the USB is in.)

  Restart rules
  - Every other step is finished before any restart is considered.
  - No restart if the name already matched and no installer asked for a reboot.
  - $RestartMode = 'Script' : this script restarts the PC itself (default).
  - $RestartMode = 'None'   : this script never restarts; it only logs that a restart is
                              needed, so Deep Freeze Cloud or an admin can do it.
  - If someone else has already scheduled a restart, shutdown.exe returns error 1190 and
    this script does not schedule a second one.
  - If the rename itself fails, there is no restart (same as v2 and v3).

  Results and exit code
  - Each component ends as Success, AlreadyInstalled, Skipped or Failed (with its exit code)
    and the final summary is written to the log and to PostImage-Summary.json.
  - The script exit code is 1 if any component that applied to this PC Failed, or if the
    rename failed, and 0 otherwise. This is decided only after every other step has run.
    (v3 returned 0 when an install failed, because the retry task was taking over. v4
    returns 1 as requested. Set $ExitNonZeroOnComponentFailure = $false for the v3
    behaviour. A failed rename still returns 1, as in v2 and v3. A serial number that is
    not in the table, or is marked SKIP, still returns 0 and changes nothing.)

  Retry task (LBE-iCAM-RegFix, kept under the same name as v2/v3 so old PCs are cleaned up)
  A small helper, C:\ProgramData\LBE\iCAM-RegFix.ps1, runs at startup and every 15 minutes
  as SYSTEM. It re-tries only what is still missing: iCAM (USB if present, otherwise the
  internet), Office and Print In City (only when the USB is found at that moment) and the
  registry values. It uses the same install code as this script and never restarts the PC.
  It removes its own task and files once everything it was asked to fix is done, and gives
  up after 7 days or about 700 runs. It needs the PC to be Thawed.

  Logs (all under C:\ProgramData\LBE\PostImaging\Logs)
  - PostImage-Main.log        main transcript-style log, every line time-stamped
  - PostImage-Summary.json    machine-readable summary of the run
  - Office.log, iCAM.log, PrintInCity.log   what this script did for each component
  - Office-ODT\               Office Deployment Tool logs (see the Office notes below)
  - Office-OSPP.log           OSPP.VBS /act and /dstatus output
  - iCAM-WorkstationClient-msi.log   verbose MSI log
  - C:\Windows\Temp\PostImage-Rename.log  the same main log lines, kept for continuity
    (every line is written to both files as it happens)

  Office notes
  - The configuration.xml on the USB is copied to a local work folder first. If the USB
    folder has Office\Data (pre-downloaded source), the copy gets Add SourcePath set to
    the USB Office2024LTSC folder so setup does not fall back to the old network share.
    The original and new SourcePath are logged. If there is no Office\Data folder,
    SourcePath is left as it is and a WARNING is logged.
  - The local copy of the xml may contain the MAK product key, so it is deleted after the
    install and the xml is never written to the log.

  Version notes
  - v1: rename by serial number, iCAM registry values.
  - v2: registry values in both views with read-back, iCAM detection, retry task, single
        controlled restart at the end.
  - v3: iCAM Workstation Control Client install (USB-less, internet download), Print Client
        not installed, retry task also re-tries the install.
  - v4: ONE script for everything: Office 2024 LTSC and Print In City added, installers
        read from the imaging USB drive (no network share), iCAM prefers the USB, central
        logs and summary JSON, per-component results, retry task covers all components.

  To add or change devices, edit the table below (Role: CLIENT, ADMIN, PUBLIC or SKIP).
#>

# ---------------------------------------------------------------------------
# Settings (safe to edit)
# ---------------------------------------------------------------------------
# >>> SETTINGS BEGIN (the parse check evaluates everything up to SETTINGS END; keep it to plain assignments)
$ScriptVersion = '4'

# --- Which components to install -------------------------------------------
$InstallOffice          = $true
$InstallICamWorkstation = $true
$InstallPrintInCity     = $true

# Which roles get which component. Roles in the device table: CLIENT, ADMIN, PUBLIC, SKIP.
# SKIP devices are never touched.
# iCAM: CLIENT only (confirmed by Usman).
# Office and Print In City: library CLIENT PCs only (confirmed by Usman).
$ICamInstallRoles   = @('CLIENT')
$OfficeInstallRoles = @('CLIENT')
$PicInstallRoles    = @('CLIENT')

# --- Restart ----------------------------------------------------------------
# 'Script' = this script restarts the PC itself (default).
# 'None'   = never restart from here; just log that a restart is needed.
$RestartMode = 'Script'

$RestartDelaySeconds   = 30     # delay passed to shutdown.exe /t
$RestartWaitMaxSeconds = 600    # wait up to about 10 minutes for installers to finish
$RestartPollSeconds    = 15     # how often to check while waiting
# If installers are still running after the wait, should we restart anyway?
# $false (default) = do not restart; log that a restart is needed. $true = restart regardless.
$RestartIfStillBusy    = $false

# $true (default) = exit code 1 if any component that applied to this PC failed.
# $false          = like v3: failed installs do not change the exit code (the rename still can).
# $true confirmed by Usman: the DFC task should show as failed.
$ExitNonZeroOnComponentFailure = $true

# --- Logs and work folders ---------------------------------------------------
$LogDir        = 'C:\ProgramData\LBE\PostImaging\Logs'
$WorkRoot      = 'C:\ProgramData\LBE\PostImaging\Work'
$LogFile       = 'C:\ProgramData\LBE\PostImaging\Logs\PostImage-Main.log'
$SummaryJson   = 'C:\ProgramData\LBE\PostImaging\Logs\PostImage-Summary.json'
# Every main-log line is ALSO written here, so the v2/v3 log location keeps working.
$LegacyLogFile = 'C:\Windows\Temp\PostImage-Rename.log'
$LogPrefix     = ''     # the retry helper sets this to '[RegFix] '
$RunSuffix     = ''     # the retry helper sets this to '-retryN' so its logs do not overwrite

# --- Imaging USB drive --------------------------------------------------------
# Leave $UsbRootOverride empty for automatic detection, or set it, for example to
# 'F:\Deepfreeze', to force a path.
$UsbRootOverride      = ''
$UsbPreferredPath     = 'E:\Deepfreeze'     # used first if it exists (and no override is set)
$UsbFolderName        = 'Deepfreeze'        # folder looked for on every other drive
$UsbExpectedSubfolders = @('Office2024LTSC', 'PrintInCity', 'iCAMWorkstation')
# If Office or Print In City are needed and no USB is found, keep looking for this long.
# (ASSUMPTION: a USB drive can take a few seconds to appear after the PC has started.)
$UsbWaitSeconds = 30
$UsbPollSeconds = 5

# --- Preflight ----------------------------------------------------------------
# Wait for another install (more than one msiexec.exe process) before each component.
$MsiIdleWaitSeconds = 300
$MsiIdlePollSeconds = 15

# --- Office LTSC 2024 -----------------------------------------------------------
$OfficeFolderName = 'Office2024LTSC'
$OfficeSetupName  = 'setup.exe'
$OfficeXmlName    = 'configuration.xml'
# $false (default) = run setup.exe straight from the USB. $true = copy the whole Office
# folder to the work folder first and install from there (needs a lot more disk space).
$OfficeCopySourceLocally = $false
# $true = add <Logging Level="Standard" Path="..."/> to the local copy of the xml if it has
# no Logging element. ODT logs then go to $OfficeOdtLogDir. If the xml already has a
# Logging element it is left alone.
$OfficeInjectLogging = $true
$OfficeOdtLogDir     = 'C:\ProgramData\LBE\PostImaging\Logs\Office-ODT'
# Minimum free space on the system drive before Office is attempted.
# ASSUMPTION: 10 GB is a cautious number chosen here, not a Microsoft figure. Change it.
$OfficeMinFreeSpaceGB = 10
# Run OSPP.VBS /act and /dstatus after the install (as Usman's old Office script did).
$OfficeActivate     = $true
$OfficeSuccessCodes = @(0)
$OfficeRebootCodes  = @(1641, 3010)   # ASSUMPTION: setup.exe may return these; treated as "reboot needed"

# --- Print In City ----------------------------------------------------------------
$PicFolderName      = 'PrintInCity'
$PicInstallerName   = 'pic_driver_v303.exe'
$PicArguments       = '/S'
$PicDisplayNamePattern = 'Print\s*In\s*City|PrintInCity'   # regex, from Usman's old script
$PicCopyLocal       = $true           # copy the installer to the work folder and run it from there
$PicSuccessCodes    = @(0)
$PicRebootCodes     = @(1641, 3010)   # ASSUMPTION: treated as "reboot needed" if returned

# --- iCAM Workstation Control Client -----------------------------------------------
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

# Folder name under the USB Deepfreeze folder. The script looks there for the MSI itself or
# for the zip. If neither is there, it downloads the zip (set the switch to $false to stop that).
$ICamUsbFolderName = 'iCAMWorkstation'
$ICamAllowInternetFallback = $true

# Taken from the customer's separate iCAM install script.
$ICamWorkDir       = 'C:\ProgramData\Faronics\iCAMDeploy'
$ICamWCUrl         = 'https://updates.imil.uk/versions/WC/WCClient5100.zip'
$ICamWCZipName     = 'WCClient5100.zip'
$ICamWCExtractName = 'WC'
$ICamWCMsiName     = 'iCAM Workstation Control Client 5.10.1.0 SSL.msi'
$ICamWCMsiLog      = 'C:\ProgramData\LBE\PostImaging\Logs\iCAM-WorkstationClient-msi.log'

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

# Registry values to set on CLIENT PCs (path below HKLM, value name)
$ICamValues = @(
    @{ SubKey = 'SOFTWARE\Insight Media\Cafe Client';  Name = 'ServerAddress' },
    @{ SubKey = 'SOFTWARE\Insight Media\Print Client'; Name = 'Server IP' }
)

# --- Retry task -----------------------------------------------------------------------
$RegFixTaskName        = 'LBE-iCAM-RegFix'
$RegFixDir             = 'C:\ProgramData\LBE'
$RegFixScript          = 'C:\ProgramData\LBE\iCAM-RegFix.ps1'
$RegFixCounter         = 'C:\ProgramData\LBE\iCAM-RegFix.counter'
$RegFixIntervalMinutes = 15
$RegFixGiveUpDays      = 7
$RegFixGiveUpRuns      = 700
# The first timed run happens this long after the task is registered (v3 used 2 minutes).
# Longer now, so a retry cannot start an Office install while this script is still waiting
# to restart the PC. The task also runs at every startup.
$RegFixFirstRunDelayMinutes = 15
# The helper may install Office, so it may run for a long time. Overlapping runs are still
# prevented (IgnoreNew).
$RegFixTimeLimitMinutes = 120
# <<< SETTINGS END

# Names of the settings the retry helper needs. They are copied into the helper script
# when the task is registered (the helper then runs the same install functions as this script).
$HelperSettingNames = @(
    'LogFile', 'LegacyLogFile', 'LogDir', 'WorkRoot', 'LogPrefix', 'RunSuffix',
    'UsbRootOverride', 'UsbPreferredPath', 'UsbFolderName', 'UsbExpectedSubfolders', 'UsbPollSeconds',
    'MsiIdleWaitSeconds', 'MsiIdlePollSeconds',
    'OfficeFolderName', 'OfficeSetupName', 'OfficeXmlName', 'OfficeCopySourceLocally', 'OfficeInjectLogging',
    'OfficeOdtLogDir', 'OfficeMinFreeSpaceGB', 'OfficeActivate', 'OfficeSuccessCodes', 'OfficeRebootCodes',
    'PicFolderName', 'PicInstallerName', 'PicArguments', 'PicDisplayNamePattern', 'PicCopyLocal',
    'PicSuccessCodes', 'PicRebootCodes',
    'ICamUninstallPatterns', 'ICamUsbFolderName', 'ICamAllowInternetFallback', 'ICamWorkDir', 'ICamWCUrl',
    'ICamWCZipName', 'ICamWCExtractName', 'ICamWCMsiName', 'ICamWCMsiLog',
    'ICamMsiSuccessCodes', 'ICamMsiRebootCodes', 'ICamMsiBusyCode', 'ICamDownloadAttempts',
    'ICamDownloadPauseSeconds', 'ICamDownloadTimeoutSeconds', 'ICamMsiBusyRetries', 'ICamMsiBusyPauseSeconds',
    'ICamValues'
)

# Functions copied into the retry helper (same code as this script uses).
$HelperFunctionNames = @(
    'Write-Log', 'Open-HklmView', 'Add-ComponentResult',
    'Set-ICamValues', 'Test-ICamValues', 'Get-ICamClientMatch', 'Test-ICamWorkstationInstalled',
    'Get-ICamDownload', 'Get-ICamMsiFromZip', 'Remove-ICamInstallFiles', 'Invoke-ICamMsi', 'Install-ICamWorkstation',
    'Wait-ForMsiIdle', 'Get-FreeSpaceGB', 'Find-UsbRootOnce', 'Find-UsbRoot',
    'Get-OfficeC2RInfo', 'Test-OfficeProductPresent', 'Update-OfficeConfigXml', 'Invoke-OfficeActivation', 'Install-Office',
    'Get-PicMatch', 'Install-PrintInCity'
)

# Run state
$script:Results       = [ordered]@{}
$script:CurrentLog    = $null
$script:UsbRootMethod = ''

# ---------------------------------------------------------------------------
# Logging and results
# ---------------------------------------------------------------------------
# Write-Host is used (rather than Write-Output) so that functions below can return
# values without the log lines getting mixed in. In powershell.exe it still goes to stdout.
# Every line goes to the main log, to the legacy log in C:\Windows\Temp and, while a
# component is running, to that component's own log ($script:CurrentLog).
function Write-Log {
    param([string]$Msg)
    $line = "{0}  {1}{2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $LogPrefix, $Msg
    foreach ($f in @($LogFile, $LegacyLogFile, $script:CurrentLog)) {
        if ($f) { try { Add-Content -Path $f -Value $line -ErrorAction Stop } catch { } }
    }
    Write-Host $line
}

# Records the outcome of one component. Status: Success, AlreadyInstalled, Skipped or Failed.
function Add-ComponentResult {
    param(
        [string]$Name,
        [string]$Status,
        [object]$ExitCode = $null,
        [string]$Detail = '',
        [bool]$RebootNeeded = $false,
        [string]$Source = ''
    )
    $script:Results[$Name] = [ordered]@{
        Status       = $Status
        ExitCode     = $ExitCode
        Detail       = $Detail
        RebootNeeded = $RebootNeeded
        Source       = $Source
        Log          = $script:CurrentLog
    }
    $codeText = ''
    if ($null -ne $ExitCode) { $codeText = " (exit code $ExitCode)" }
    $rebootText = ''
    if ($RebootNeeded) { $rebootText = ' [reboot needed]' }
    Write-Log "RESULT $($Name): $Status$codeText$rebootText - $Detail"
}

# ---------------------------------------------------------------------------
# Helper functions
# ---------------------------------------------------------------------------

# Opens HKLM in a chosen registry view. Registry64 = HKLM\SOFTWARE as seen by 64-bit
# programs. Registry32 = the same data as 32-bit programs see it, which on 64-bit Windows
# is HKLM\SOFTWARE\WOW6432Node. Using the views explicitly means the result is the same
# whether this script runs in 32-bit or 64-bit PowerShell.
function Open-HklmView {
    param([string]$View)
    return [Microsoft.Win32.RegistryKey]::OpenBaseKey(
        [Microsoft.Win32.RegistryHive]::LocalMachine,
        [Microsoft.Win32.RegistryView]$View)
}

# Writes both iCAM values (REG_SZ) into both registry views, creating keys if missing.
function Set-ICamValues {
    param([string]$AdminHost)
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
function Test-ICamValues {
    param([string]$AdminHost)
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

# Waits (up to $MsiIdleWaitSeconds) while more than one msiexec.exe process is running.
# One msiexec.exe is normally just the idle Windows Installer service (ASSUMPTION carried
# over from v2); more than one means an install is probably running. Never fails: if it is
# still busy at the end it logs that and carries on (the iCAM MSI step also handles 1618).
function Wait-ForMsiIdle {
    param([string]$Context = '')
    $deadline = (Get-Date).AddSeconds($MsiIdleWaitSeconds)
    while ($true) {
        $msi = @(Get-Process -Name msiexec -ErrorAction SilentlyContinue)
        if ($msi.Count -le 1) { return $true }
        if ((Get-Date) -ge $deadline) {
            Write-Log "WARNING: $($msi.Count) msiexec.exe processes still running after $MsiIdleWaitSeconds seconds ($Context). Carrying on."
            return $false
        }
        Write-Log "Waiting for another install to finish ($($msi.Count) msiexec.exe processes; $Context). Checking again in $MsiIdlePollSeconds seconds."
        Start-Sleep -Seconds $MsiIdlePollSeconds
    }
}

# Free space in GB on a drive such as 'C:'. Returns $null if it cannot be read.
function Get-FreeSpaceGB {
    param([string]$Drive)
    try {
        $di = New-Object System.IO.DriveInfo($Drive)
        return [math]::Round($di.AvailableFreeSpace / 1GB, 1)
    } catch {
        return $null
    }
}

# ---------------------------------------------------------------------------
# Imaging USB drive detection
# ---------------------------------------------------------------------------

# One detection pass. Returns the \Deepfreeze folder path, or $null. Sets
# $script:UsbRootMethod to say how it was found.
function Find-UsbRootOnce {
    # 1. Explicit override
    if ($UsbRootOverride) {
        if (Test-Path -LiteralPath $UsbRootOverride -PathType Container) {
            $script:UsbRootMethod = 'override'
            return $UsbRootOverride
        }
        Write-Log "WARNING: UsbRootOverride '$UsbRootOverride' does not exist. Falling back to detection."
    }
    # 2. The usual place (E:\Deepfreeze)
    if ($UsbPreferredPath -and (Test-Path -LiteralPath $UsbPreferredPath -PathType Container)) {
        $script:UsbRootMethod = 'preferred path'
        return $UsbPreferredPath
    }
    # 3. Scan the drives. Win32_LogicalDisk DriveType: 2 = removable, 3 = local disk,
    #    5 = optical. Network drives (4) are left out on purpose: no share is used.
    #    The system drive is left out too (a stray local \Deepfreeze folder is not the USB).
    $letters = @()
    try {
        $disks = @(Get-CimInstance -ClassName Win32_LogicalDisk -ErrorAction Stop | Where-Object { $_.DriveType -in 2, 3, 5 })
        $letters = @($disks | ForEach-Object { $_.DeviceID })
    } catch {
        Write-Log "Win32_LogicalDisk query failed ($($_.Exception.Message)). Using Get-PSDrive instead."
        $letters = @(Get-PSDrive -PSProvider FileSystem -ErrorAction SilentlyContinue |
            Where-Object { $_.Root -match '^[A-Za-z]:\\$' -and -not $_.DisplayRoot } |
            ForEach-Object { $_.Root.Substring(0, 2) })
    }
    $best = $null
    $bestCount = 0
    foreach ($l in $letters) {
        if ($l -ieq $env:SystemDrive) { continue }
        $cand = $l + '\' + $UsbFolderName
        if (-not (Test-Path -LiteralPath $cand -PathType Container)) { continue }
        $count = 0
        foreach ($s in $UsbExpectedSubfolders) {
            if (Test-Path -LiteralPath ($cand + '\' + $s) -PathType Container) { $count++ }
        }
        Write-Log "Found $cand with $count of $(@($UsbExpectedSubfolders).Count) expected subfolders."
        if ($count -gt $bestCount) { $best = $cand; $bestCount = $count }
    }
    if ($best) {
        $script:UsbRootMethod = 'drive scan'
        return $best
    }
    return $null
}

# Finds the USB Deepfreeze folder, polling for up to $WaitSeconds. Returns the path or $null.
function Find-UsbRoot {
    param([int]$WaitSeconds = 0)
    $deadline = (Get-Date).AddSeconds($WaitSeconds)
    while ($true) {
        $found = Find-UsbRootOnce
        if ($found) { return $found }
        if ((Get-Date) -ge $deadline) { return $null }
        Write-Log "No Deepfreeze folder found yet. Checking again in $UsbPollSeconds seconds."
        Start-Sleep -Seconds $UsbPollSeconds
    }
}

# ---------------------------------------------------------------------------
# iCAM Workstation Control Client install
# ---------------------------------------------------------------------------

# True if a Workstation Control Client entry is in the uninstall list.
function Test-ICamWorkstationInstalled {
    $m = Get-ICamClientMatch
    if ($m) { Write-Log "iCAM Workstation Control Client looks installed: $m"; return $true }
    return $false
}

# Downloads a file, retrying up to $ICamDownloadAttempts times. Returns $true on success.
function Get-ICamDownload {
    param([string]$Url, [string]$OutFile)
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

# Extracts a zip and returns the full path of the Workstation Control Client MSI inside it,
# or $null (the reason is logged).
function Get-ICamMsiFromZip {
    param([string]$ZipPath, [string]$ExtractPath)
    try {
        if (Test-Path -LiteralPath $ExtractPath) { Remove-Item -LiteralPath $ExtractPath -Recurse -Force -ErrorAction SilentlyContinue }
        Write-Log "Extracting $ZipPath to $ExtractPath"
        Expand-Archive -LiteralPath $ZipPath -DestinationPath $ExtractPath -Force -ErrorAction Stop
        $msi = Get-ChildItem -LiteralPath $ExtractPath -Filter $ICamWCMsiName -Recurse -File -ErrorAction SilentlyContinue |
               Select-Object -First 1
        if (-not $msi) {
            Write-Log "ERROR: MSI '$ICamWCMsiName' was not found in $ExtractPath."
            return $null
        }
        return $msi.FullName
    } catch {
        Write-Log "ERROR extracting $($ZipPath): $($_.Exception.Message)"
        return $null
    }
}

# Removes the downloaded zip and the extracted folder (only ever the local work copies).
function Remove-ICamInstallFiles {
    param([string]$ZipPath, [string]$ExtractPath)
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
function Invoke-ICamMsi {
    param([string]$MsiPath, [string]$MsiLog)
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

# Installs the Workstation Control Client if it is not already installed. Source order:
# USB MSI, USB zip, then (if allowed) the internet download. Records its own result.
# Never throws and never restarts the PC.
function Install-ICamWorkstation {
    param([string]$UsbRoot = '')
    $script:CurrentLog = $LogDir + '\iCAM' + $RunSuffix + '.log'
    Write-Log '--- iCAM Workstation Control Client ---'
    $msiLogPath  = $ICamWCMsiLog -replace '\.log$', ($RunSuffix + '.log')
    $zipPath     = $ICamWorkDir + '\' + $ICamWCZipName
    $extractPath = $ICamWorkDir + '\' + $ICamWCExtractName
    try {
        if (Test-ICamWorkstationInstalled) {
            Add-ComponentResult -Name 'ICam' -Status 'AlreadyInstalled' -Detail 'Workstation Control Client already in the uninstall list; install skipped.'
            return
        }
        Write-Log 'iCAM Workstation Control Client not detected. Starting the install.'
        if (-not (Test-Path -LiteralPath $ICamWorkDir)) { New-Item -Path $ICamWorkDir -ItemType Directory -Force | Out-Null }

        $msiPath = $null
        $source  = ''
        # --- 1. USB ---
        if ($UsbRoot) {
            $usbDir = $UsbRoot + '\' + $ICamUsbFolderName
            if (Test-Path -LiteralPath $usbDir -PathType Container) {
                $usbMsi = Get-ChildItem -LiteralPath $usbDir -Filter $ICamWCMsiName -Recurse -File -ErrorAction SilentlyContinue | Select-Object -First 1
                if ($usbMsi) {
                    $msiPath = $usbMsi.FullName
                    $source  = 'USB (MSI)'
                } else {
                    $usbZip = Get-ChildItem -LiteralPath $usbDir -Filter $ICamWCZipName -Recurse -File -ErrorAction SilentlyContinue | Select-Object -First 1
                    if ($usbZip) {
                        Write-Log "Using the zip on the USB: $($usbZip.FullName)"
                        $msiPath = Get-ICamMsiFromZip $usbZip.FullName $extractPath
                        if ($msiPath) { $source = 'USB (zip)' } else { Write-Log 'The USB zip did not give a usable MSI.' }
                    } else {
                        Write-Log "Neither '$ICamWCMsiName' nor '$ICamWCZipName' was found in $usbDir."
                    }
                }
            } else {
                Write-Log "No iCAM folder on the USB ($usbDir)."
            }
        } else {
            Write-Log 'No USB Deepfreeze folder available for iCAM.'
        }
        # --- 2. Internet fallback ---
        if (-not $msiPath) {
            if (-not $ICamAllowInternetFallback) {
                Add-ComponentResult -Name 'ICam' -Status 'Failed' -Detail 'No iCAM installer on the USB and the internet fallback is switched off.'
                return
            }
            Write-Log "Falling back to the internet download: $ICamWCUrl"
            if (-not (Get-ICamDownload $ICamWCUrl $zipPath)) {
                Add-ComponentResult -Name 'ICam' -Status 'Failed' -Detail "Could not download $ICamWCUrl after $ICamDownloadAttempts attempts." -Source 'Internet'
                return
            }
            $msiPath = Get-ICamMsiFromZip $zipPath $extractPath
            $source  = 'Internet'
            if (-not $msiPath) {
                Add-ComponentResult -Name 'ICam' -Status 'Failed' -Detail 'Downloaded zip did not contain the expected MSI.' -Source $source
                return
            }
        }
        Write-Log "iCAM install source used: $source"
        Write-Log "MSI: $msiPath"
        Write-Log "MSI log will be written to $msiLogPath"

        $null = Wait-ForMsiIdle 'before the iCAM install'
        $code = Invoke-ICamMsi $msiPath $msiLogPath

        $reboot = $false
        if ($ICamMsiSuccessCodes -contains $code) {
            $status = 'Success'
        } elseif ($ICamMsiRebootCodes -contains $code) {
            $status = 'Success'
            $reboot = $true
            Write-Log "The MSI reported that a reboot is needed (exit code $code). It will be handled by the single restart at the end."
        } else {
            Add-ComponentResult -Name 'ICam' -Status 'Failed' -ExitCode $code -Detail "msiexec failed. See MSI log: $msiLogPath" -Source $source
            return
        }
        # Confirm it now appears in the uninstall list (a reboot-needed install may only
        # show up after the restart, which is logged but not treated as a failure).
        if (Test-ICamWorkstationInstalled) {
            $detail = "Installed. MSI log: $msiLogPath"
        } else {
            $detail = "msiexec reported success but the Workstation Control Client is not in the uninstall list yet (the DisplayName pattern is an unconfirmed assumption). MSI log: $msiLogPath"
            Write-Log "Warning: $detail"
        }
        Add-ComponentResult -Name 'ICam' -Status $status -ExitCode $code -Detail $detail -RebootNeeded $reboot -Source $source
    } catch {
        Add-ComponentResult -Name 'ICam' -Status 'Failed' -Detail "Unexpected error: $($_.Exception.Message)"
    } finally {
        Remove-ICamInstallFiles $zipPath $extractPath
        $script:CurrentLog = $null
    }
}

# ---------------------------------------------------------------------------
# Office LTSC 2024
# ---------------------------------------------------------------------------

# Reads HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration (64-bit view).
# Returns @{ ProductReleaseIds; VersionToReport } or $null if the key is not there.
function Get-OfficeC2RInfo {
    $base = $null
    try {
        $base = Open-HklmView 'Registry64'
        $k = $base.OpenSubKey('SOFTWARE\Microsoft\Office\ClickToRun\Configuration')
        if (-not $k) { return $null }
        $info = @{
            ProductReleaseIds = [string]$k.GetValue('ProductReleaseIds')
            VersionToReport   = [string]$k.GetValue('VersionToReport')
        }
        $k.Close()
        return $info
    } catch {
        Write-Log "ERROR reading the ClickToRun configuration: $($_.Exception.Message)"
        return $null
    } finally {
        if ($base) { $base.Close() }
    }
}

# True if every product ID from configuration.xml appears in ProductReleaseIds.
# If no product IDs are known it returns $false (it cannot confirm anything).
function Test-OfficeProductPresent {
    param([string[]]$ProductIds)
    $ids = @($ProductIds | Where-Object { $_ })
    if ($ids.Count -eq 0) { return $false }
    $info = Get-OfficeC2RInfo
    if ((-not $info) -or (-not $info.ProductReleaseIds)) { return $false }
    $have = @($info.ProductReleaseIds -split '[,;\s]+' | Where-Object { $_ })
    foreach ($id in $ids) {
        if ($have -notcontains $id) { return $false }
    }
    return $true
}

# Reads configuration.xml. If $LocalXml is given, also writes a modified local copy:
#  - Add SourcePath is set to $SourceDir when $HasData is true (the USB folder holds
#    Office\Data), so setup does not fall back to an old network path. Otherwise it is
#    left exactly as it is.
#  - A Logging element is added if the xml has none and $OfficeInjectLogging is on.
# Returns @{ Ok; Error; ProductIds; OriginalSourcePath; NewSourcePath; LoggingPath }.
# ASSUMPTIONS (ODT behaviour as described by Usman's brief, not tested here): the root is
# <Configuration> with <Add> and <Product ID="..."> inside it; the Add SourcePath attribute
# is the folder that holds the Office\Data folder; the order of child elements does not matter.
function Update-OfficeConfigXml {
    param([string]$SourceXml, [string]$LocalXml, [string]$SourceDir, [bool]$HasData)
    $r = @{ Ok = $false; Error = ''; ProductIds = @(); OriginalSourcePath = ''; NewSourcePath = ''; LoggingPath = '' }
    try {
        $doc = New-Object System.Xml.XmlDocument
        $doc.Load($SourceXml)
        $cfg = $doc.DocumentElement
        if ((-not $cfg) -or ($cfg.Name -ne 'Configuration')) { throw 'The root element is not <Configuration>.' }
        $ids = @()
        foreach ($p in $cfg.SelectNodes('Add/Product')) {
            $id = $p.GetAttribute('ID')
            if ($id) { $ids += $id }
        }
        $r.ProductIds = $ids
        $add = $cfg.SelectSingleNode('Add')
        if ($add) {
            $r.OriginalSourcePath = $add.GetAttribute('SourcePath')
            $r.NewSourcePath      = $r.OriginalSourcePath
        }
        $existing = $cfg.SelectSingleNode('Logging')
        if ($existing) { $r.LoggingPath = $existing.GetAttribute('Path') }
        if (-not $LocalXml) {
            $r.Ok = $true
            return $r
        }
        if ($add -and $HasData) {
            $add.SetAttribute('SourcePath', $SourceDir)
            $r.NewSourcePath = $SourceDir
        }
        if ((-not $existing) -and $OfficeInjectLogging) {
            $el = $doc.CreateElement('Logging')
            $el.SetAttribute('Level', 'Standard')
            $el.SetAttribute('Path', $OfficeOdtLogDir)
            [void]$cfg.AppendChild($el)
            $r.LoggingPath = $OfficeOdtLogDir
        }
        $ws = New-Object System.Xml.XmlWriterSettings
        $ws.Encoding = New-Object System.Text.UTF8Encoding($false)
        $ws.Indent = $true
        $w = [System.Xml.XmlWriter]::Create($LocalXml, $ws)
        try { $doc.Save($w) } finally { $w.Close() }
        $r.Ok = $true
    } catch {
        $r.Error = $_.Exception.Message
    }
    return $r
}

# Activates Office through OSPP.VBS and logs the licence status. Returns $true if the
# status output says licensed, $false if not, $null if OSPP.VBS was not found.
# The full output goes to Office-OSPP.log (it can show part of the product key, so only the
# licence name and status lines are copied into the main log).
# ASSUMPTION: OSPP /dstatus prints lines such as "LICENSE NAME:" and "LICENSE STATUS:  ---LICENSED---".
function Invoke-OfficeActivation {
    $pf86 = [Environment]::GetEnvironmentVariable('ProgramFiles(x86)')
    $ospp = @(($env:ProgramFiles + '\Microsoft Office\Office16\OSPP.VBS'),
              ($pf86 + '\Microsoft Office\Office16\OSPP.VBS')) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    if (-not $ospp) {
        Write-Log 'WARNING: OSPP.VBS not found - activation not checked.'
        return $null
    }
    $osppLog = $LogDir + '\Office-OSPP' + $RunSuffix + '.log'
    Write-Log "Activating Office with $ospp (output: $osppLog)"
    try {
        "{0}  cscript OSPP.VBS /act" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') | Out-File -FilePath $osppLog -Append -Encoding ASCII
        $act = & cscript.exe //nologo $ospp /act 2>&1
        $act | Out-File -FilePath $osppLog -Append -Encoding ASCII
        "{0}  cscript OSPP.VBS /dstatus" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') | Out-File -FilePath $osppLog -Append -Encoding ASCII
        $status = & cscript.exe //nologo $ospp /dstatus 2>&1
        $status | Out-File -FilePath $osppLog -Append -Encoding ASCII
        foreach ($l in @($status | Where-Object { $_ -match 'LICENSE NAME|LICENSE STATUS|ERROR' })) { Write-Log "OSPP: $l" }
        $text = $status | Out-String
        return [bool]($text -match '---LICENSED---')
    } catch {
        Write-Log "ERROR running OSPP.VBS: $($_.Exception.Message)"
        return $false
    }
}

# Installs Office LTSC 2024 from the USB. Records its own result. Never throws.
function Install-Office {
    param([string]$UsbRoot = '')
    $script:CurrentLog = $LogDir + '\Office' + $RunSuffix + '.log'
    Write-Log '--- Office LTSC Professional Plus 2024 ---'
    $workDir  = $WorkRoot + '\Office'
    $localXml = $workDir + '\' + $OfficeXmlName
    $localSrc = $workDir + '\Source'
    try {
        if (-not $UsbRoot) {
            Add-ComponentResult -Name 'Office' -Status 'Failed' -Detail 'The USB Deepfreeze folder was not found, so there is no Office source.'
            return
        }
        $src      = $UsbRoot + '\' + $OfficeFolderName
        $setupSrc = $src + '\' + $OfficeSetupName
        $xmlSrc   = $src + '\' + $OfficeXmlName
        foreach ($f in @($setupSrc, $xmlSrc)) {
            if (-not (Test-Path -LiteralPath $f -PathType Leaf)) {
                Add-ComponentResult -Name 'Office' -Status 'Failed' -Detail "Not found: $f" -Source $src
                return
            }
        }
        $hasData = Test-Path -LiteralPath ($src + '\Office\Data') -PathType Container
        Write-Log "Office source folder: $src (Office\Data present: $hasData)"

        $probe = Update-OfficeConfigXml -SourceXml $xmlSrc -LocalXml '' -SourceDir $src -HasData $hasData
        if (-not $probe.Ok) {
            Add-ComponentResult -Name 'Office' -Status 'Failed' -Detail "Could not read $($xmlSrc): $($probe.Error)" -Source $src
            return
        }
        Write-Log "Products in configuration.xml: $((@($probe.ProductIds)) -join ', ')"

        $licensed = $null
        if (Test-OfficeProductPresent $probe.ProductIds) {
            $info = Get-OfficeC2RInfo
            Write-Log "ClickToRun already shows the product(s): $($info.ProductReleaseIds) version $($info.VersionToReport). Install skipped."
            if ($OfficeActivate) { $licensed = Invoke-OfficeActivation }
            Add-ComponentResult -Name 'Office' -Status 'AlreadyInstalled' -Detail "ProductReleaseIds $($info.ProductReleaseIds), version $($info.VersionToReport). Activation confirmed: $licensed" -Source $src
            return
        }

        $free = Get-FreeSpaceGB $env:SystemDrive
        Write-Log "Free space on $($env:SystemDrive): $free GB (minimum for Office: $OfficeMinFreeSpaceGB GB)"
        if (($null -ne $free) -and ($free -lt $OfficeMinFreeSpaceGB)) {
            Add-ComponentResult -Name 'Office' -Status 'Failed' -Detail "Only $free GB free on $($env:SystemDrive); $OfficeMinFreeSpaceGB GB needed (OfficeMinFreeSpaceGB)." -Source $src
            return
        }
        $null = Wait-ForMsiIdle 'before the Office install'

        if (-not (Test-Path -LiteralPath $workDir)) { New-Item -Path $workDir -ItemType Directory -Force | Out-Null }
        $sourceDir = $src
        $setupExe  = $setupSrc
        if ($OfficeCopySourceLocally) {
            Write-Log "Copying the Office folder to $localSrc (OfficeCopySourceLocally is on)..."
            Copy-Item -LiteralPath $src -Destination $localSrc -Recurse -Force -ErrorAction Stop
            $sourceDir = $localSrc
            $setupExe  = $localSrc + '\' + $OfficeSetupName
        }

        $upd = Update-OfficeConfigXml -SourceXml ($sourceDir + '\' + $OfficeXmlName) -LocalXml $localXml -SourceDir $sourceDir -HasData $hasData
        if (-not $upd.Ok) {
            Add-ComponentResult -Name 'Office' -Status 'Failed' -Detail "Could not prepare the local configuration.xml: $($upd.Error)" -Source $src
            return
        }
        $origText = $upd.OriginalSourcePath
        if (-not $origText) { $origText = '(none)' }
        $newText = $upd.NewSourcePath
        if (-not $newText) { $newText = '(none - ODT uses the folder setup.exe is in)' }
        Write-Log "configuration.xml SourcePath: original = $origText ; new = $newText"
        if (-not $hasData) {
            Write-Log "WARNING: there is no Office\Data folder in $sourceDir, so SourcePath was left as it is. Setup may try to download Office from the Microsoft CDN, or use whatever SourcePath the xml has."
            if ($upd.OriginalSourcePath -like '\\*') {
                Write-Log "WARNING: the xml SourcePath is a network path ($($upd.OriginalSourcePath)). This script is meant to avoid the old network share."
            }
        }
        if ($upd.LoggingPath) {
            Write-Log "ODT logs go to: $($upd.LoggingPath) (Logging element in the xml)"
        } else {
            Write-Log 'ODT logs: no Logging element, so ODT writes to the temp folder of the account running it, which is C:\Windows\Temp for SYSTEM (ASSUMPTION from the brief).'
        }
        if ($upd.LoggingPath -and (-not (Test-Path -LiteralPath $upd.LoggingPath))) {
            New-Item -Path $upd.LoggingPath -ItemType Directory -Force -ErrorAction SilentlyContinue | Out-Null
        }

        $argText = '/configure "' + $localXml + '"'
        Write-Log "Running: $setupExe $argText"
        $p = Start-Process -FilePath $setupExe -ArgumentList $argText -Wait -PassThru -ErrorAction Stop
        $code = $p.ExitCode
        Write-Log "setup.exe exit code: $code"

        $reboot = $false
        if ($OfficeRebootCodes -contains $code) {
            $reboot = $true
            Write-Log "setup.exe reported that a reboot is needed (exit code $code). It will be handled by the single restart at the end."
        } elseif ($OfficeSuccessCodes -notcontains $code) {
            Add-ComponentResult -Name 'Office' -Status 'Failed' -ExitCode $code -Detail "setup.exe failed. See the ODT logs ($($upd.LoggingPath)) or C:\Windows\Temp." -Source $src
            return
        }

        $info = Get-OfficeC2RInfo
        if ($info) { Write-Log "Installed: $($info.ProductReleaseIds)  Version: $($info.VersionToReport)" }
        if (-not (Test-OfficeProductPresent $probe.ProductIds)) {
            Add-ComponentResult -Name 'Office' -Status 'Failed' -ExitCode $code -Detail 'setup.exe finished but the product is not shown in HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration (ProductReleaseIds).' -Source $src
            return
        }
        if ($OfficeActivate) { $licensed = Invoke-OfficeActivation }
        if ($licensed -ne $true -and $OfficeActivate) {
            Write-Log "WARNING: Office is installed but licensed status was not confirmed (see $LogDir\Office-OSPP$RunSuffix.log). Activation may need internet access."
        }
        Add-ComponentResult -Name 'Office' -Status 'Success' -ExitCode $code -Detail "ProductReleaseIds $($info.ProductReleaseIds), version $($info.VersionToReport). Activation confirmed: $licensed" -RebootNeeded $reboot -Source $src
    } catch {
        Add-ComponentResult -Name 'Office' -Status 'Failed' -Detail "Unexpected error: $($_.Exception.Message)"
    } finally {
        # The local xml copy may contain the MAK product key, so it is always removed.
        foreach ($f in @($localXml, $localSrc)) {
            try { if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Recurse -Force -ErrorAction Stop } }
            catch { Write-Log "Warning: could not remove $f : $($_.Exception.Message)" }
        }
        $script:CurrentLog = $null
    }
}

# ---------------------------------------------------------------------------
# Print In City
# ---------------------------------------------------------------------------

# Looks for Print In City in both uninstall views (DisplayName matches
# $PicDisplayNamePattern, the same regex as Usman's old script). Returns "name version" or $null.
function Get-PicMatch {
    foreach ($view in 'Registry64', 'Registry32') {
        $base = $null
        try {
            $base = Open-HklmView $view
            $uninst = $base.OpenSubKey('SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall')
            if (-not $uninst) { continue }
            foreach ($sub in $uninst.GetSubKeyNames()) {
                $sk = $uninst.OpenSubKey($sub)
                if (-not $sk) { continue }
                $dn  = $sk.GetValue('DisplayName')
                $ver = $sk.GetValue('DisplayVersion')
                $sk.Close()
                if ($dn -and ($dn -match $PicDisplayNamePattern)) { return "$dn $ver ($view)" }
            }
        } catch {
            Write-Log "ERROR searching uninstall list in $($view): $($_.Exception.Message)"
        } finally {
            if ($base) { $base.Close() }
        }
    }
    return $null
}

# Installs Print In City from the USB. Records its own result. Never throws.
function Install-PrintInCity {
    param([string]$UsbRoot = '')
    $script:CurrentLog = $LogDir + '\PrintInCity' + $RunSuffix + '.log'
    Write-Log '--- Print In City ---'
    $workDir = $WorkRoot + '\PrintInCity'
    try {
        $m = Get-PicMatch
        if ($m) {
            Add-ComponentResult -Name 'PrintInCity' -Status 'AlreadyInstalled' -Detail "Already installed: $m. Install skipped."
            return
        }
        if (-not $UsbRoot) {
            Add-ComponentResult -Name 'PrintInCity' -Status 'Failed' -Detail 'The USB Deepfreeze folder was not found, so there is no Print In City installer.'
            return
        }
        $src = $UsbRoot + '\' + $PicFolderName + '\' + $PicInstallerName
        if (-not (Test-Path -LiteralPath $src -PathType Leaf)) {
            Add-ComponentResult -Name 'PrintInCity' -Status 'Failed' -Detail "Not found: $src" -Source $src
            return
        }
        $null = Wait-ForMsiIdle 'before the Print In City install'
        $exe = $src
        if ($PicCopyLocal) {
            if (-not (Test-Path -LiteralPath $workDir)) { New-Item -Path $workDir -ItemType Directory -Force | Out-Null }
            Copy-Item -LiteralPath $src -Destination $workDir -Force -ErrorAction Stop
            $exe = $workDir + '\' + $PicInstallerName
            Write-Log "Copied $PicInstallerName to $workDir"
        }
        Write-Log "Running: $exe $PicArguments"
        $p = Start-Process -FilePath $exe -ArgumentList $PicArguments -Wait -PassThru -ErrorAction Stop
        $code = $p.ExitCode
        Write-Log "Installer exit code: $code"
        $reboot = $false
        if ($PicRebootCodes -contains $code) {
            $reboot = $true
            Write-Log "The installer reported that a reboot is needed (exit code $code). It will be handled by the single restart at the end."
        } elseif ($PicSuccessCodes -notcontains $code) {
            Add-ComponentResult -Name 'PrintInCity' -Status 'Failed' -ExitCode $code -Detail 'The installer returned an unexpected exit code (it may write no log of its own).' -Source $src
            return
        }
        $m = Get-PicMatch
        if ($m) {
            Add-ComponentResult -Name 'PrintInCity' -Status 'Success' -ExitCode $code -Detail "Installed: $m" -RebootNeeded $reboot -Source $src
        } else {
            Write-Log 'WARNING: Print In City not found in installed programs - check manually.'
            Add-ComponentResult -Name 'PrintInCity' -Status 'Success' -ExitCode $code -Detail 'Installer exit code was fine but Print In City was not found in installed programs (unverified - check manually).' -RebootNeeded $reboot -Source $src
        }
    } catch {
        Add-ComponentResult -Name 'PrintInCity' -Status 'Failed' -Detail "Unexpected error: $($_.Exception.Message)"
    } finally {
        try { if (Test-Path -LiteralPath $workDir) { Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction Stop } }
        catch { Write-Log "Warning: could not remove $workDir : $($_.Exception.Message)" }
        $script:CurrentLog = $null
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

# ---------------------------------------------------------------------------
# Retry task
# ---------------------------------------------------------------------------

# Turns a setting value into PowerShell source text (strings, numbers, booleans, arrays and
# hashtables only).
function ConvertTo-PsLiteral {
    param($Value)
    if ($null -eq $Value) { return '$null' }
    if ($Value -is [bool]) { if ($Value) { return '$true' } else { return '$false' } }
    if (($Value -is [int]) -or ($Value -is [long]) -or ($Value -is [double])) { return [string]$Value }
    if ($Value -is [hashtable]) {
        $pairs = @($Value.Keys | ForEach-Object { $_ + ' = ' + (ConvertTo-PsLiteral $Value[$_]) })
        return '@{ ' + ($pairs -join '; ') + ' }'
    }
    if ($Value -is [array]) {
        $items = @($Value | ForEach-Object { ConvertTo-PsLiteral $_ })
        return '@(' + ($items -join ', ') + ')'
    }
    return "'" + (([string]$Value) -replace "'", "''") + "'"
}

# Builds the text of the retry helper: the settings it needs, the same install functions
# this script uses, and a small main section. Nothing here touches the PC.
function New-RegFixHelperText {
    param([string]$AdminHost, [string[]]$Pending)
    # ---- helper script text (single-quoted here-string: nothing is expanded here) ----
    $template = @'
# Install retry and registry re-apply helper (version 4). Written by
# Set-ComputerNameFromSerial.ps1. Runs as SYSTEM from the scheduled task.
# It re-tries only what the main script reported as missing (Pending below):
#   ICam        - iCAM Workstation Control Client (USB if present, otherwise the internet)
#   Office      - only when the imaging USB is found during this run
#   PrintInCity - only when the imaging USB is found during this run
# and re-applies the iCAM registry values if an admin host is set. It never restarts the PC.
# It removes itself once everything it was asked to fix is done, or after the give-up limit.

# ----- settings copied from the main script -----
%%SETTINGS%%

# ----- helper settings -----
$AdminHost      = '%%ADMINHOST%%'
$TaskName       = '%%TASKNAME%%'
$Pending        = @(%%PENDING%%)
$GiveUpDays     = %%GIVEUPDAYS%%
$GiveUpRuns     = %%GIVEUPRUNS%%
$HelperFile     = $MyInvocation.MyCommand.Path
$CounterFile    = '%%COUNTER%%'
$LogPrefix      = '[RegFix] '
$script:Results       = [ordered]@{}
$script:CurrentLog    = $null
$script:UsbRootMethod = ''

# ----- functions copied from the main script -----
%%FUNCTIONS%%

# Removes the scheduled task(s), the counter file and this helper.
function Remove-Self {
    param([string]$Why)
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
foreach ($d in @($LogDir, $WorkRoot)) {
    if (-not (Test-Path -LiteralPath $d)) { try { New-Item -Path $d -ItemType Directory -Force | Out-Null } catch { } }
}
Write-Log "Run started. Admin host: '$AdminHost'. Pending: $($Pending -join ', ')"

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
$RunSuffix = '-retry' + $runs
$ageDays = ((Get-Date).ToUniversalTime() - $first).TotalDays
Write-Log ("Run {0}, first run {1} UTC ({2:N1} days ago)." -f $runs, $first.ToString('yyyy-MM-dd HH:mm'), $ageDays)

if ($ageDays -gt $GiveUpDays -or $runs -gt $GiveUpRuns) {
    Write-Log "Give-up limit reached ($GiveUpDays days or $GiveUpRuns runs). Not everything was fixed in time. See the earlier log lines for what is still missing."
    Remove-Self 'give-up limit reached'
    exit 0
}

$allDone = $true

# Look for the USB once per run (no waiting).
$usb = $null
if ($Pending.Count -gt 0) {
    $usb = Find-UsbRoot 0
    if ($usb) { Write-Log "USB Deepfreeze folder: $usb ($script:UsbRootMethod)" } else { Write-Log 'USB Deepfreeze folder not found in this run.' }
}

if ($Pending -contains 'Office') {
    if ($usb) {
        Install-Office -UsbRoot $usb
    } else {
        Write-Log 'Office retry skipped this run: the USB is not present.'
    }
    $r = $script:Results['Office']
    if ((-not $r) -or (($r.Status -ne 'Success') -and ($r.Status -ne 'AlreadyInstalled'))) { $allDone = $false }
}

if ($Pending -contains 'ICam') {
    Install-ICamWorkstation -UsbRoot $usb
    $client = Get-ICamClientMatch
    if ($client) { Write-Log "iCAM Workstation Control Client detected: $client" } else { Write-Log 'iCAM Workstation Control Client not detected yet.'; $allDone = $false }
}

if ($Pending -contains 'PrintInCity') {
    if ($usb) {
        Install-PrintInCity -UsbRoot $usb
    } else {
        Write-Log 'Print In City retry skipped this run: the USB is not present (and it is not installed yet).'
    }
    $r = $script:Results['PrintInCity']
    if ((-not $r) -or (($r.Status -ne 'Success') -and ($r.Status -ne 'AlreadyInstalled'))) { $allDone = $false }
}

if ($AdminHost) {
    Set-ICamValues $AdminHost
    if (Test-ICamValues $AdminHost) {
        Write-Log 'Both values read back correctly in both registry views.'
    } else {
        Write-Log 'Values did not read back correctly.'
        $allDone = $false
    }
}

foreach ($k in @($script:Results.Keys)) {
    if ($script:Results[$k].RebootNeeded) { Write-Log "Note: $k asked for a reboot. It takes effect at the next restart (this helper never restarts the PC)." }
}

if ($allDone) {
    Remove-Self 'everything it was asked to fix is done'
} else {
    Write-Log 'Will try again on the next run.'
}
exit 0
'@

    # ---- the settings block and the functions ----
    $settingLines = @()
    foreach ($n in $HelperSettingNames) {
        $settingLines += ('$' + $n + ' = ' + (ConvertTo-PsLiteral (Get-Variable -Name $n -ValueOnly -ErrorAction Stop)))
    }
    $nl = [Environment]::NewLine
    $functionText = ''
    foreach ($fn in $HelperFunctionNames) {
        $sb = (Get-Command -Name $fn -CommandType Function -ErrorAction Stop).ScriptBlock
        $functionText += ('function ' + $fn + ' {' + $sb.ToString() + '}' + $nl + $nl)
    }
    $pendingText = ($Pending | ForEach-Object { "'" + $_ + "'" }) -join ', '

    # ---- fill in the placeholders (settings and functions last) ----
    $text = $template
    $text = $text.Replace('%%ADMINHOST%%',  ($AdminHost -replace "'", "''"))
    $text = $text.Replace('%%TASKNAME%%',   $RegFixTaskName)
    $text = $text.Replace('%%PENDING%%',    $pendingText)
    $text = $text.Replace('%%GIVEUPDAYS%%', [string]$RegFixGiveUpDays)
    $text = $text.Replace('%%GIVEUPRUNS%%', [string]$RegFixGiveUpRuns)
    $text = $text.Replace('%%COUNTER%%',    $RegFixCounter)
    $text = $text.Replace('%%SETTINGS%%',   ($settingLines -join $nl))
    $text = $text.Replace('%%FUNCTIONS%%',  $functionText)
    return $text
}

# Writes the helper script and registers the task. Returns $true if the task was registered.
function Register-ICamRegFix {
    param([string]$AdminHost, [string[]]$Pending)
    try {
        $text = New-RegFixHelperText -AdminHost $AdminHost -Pending $Pending
        if (-not (Test-Path -LiteralPath $RegFixDir)) { New-Item -Path $RegFixDir -ItemType Directory -Force | Out-Null }
        Set-Content -LiteralPath $RegFixScript -Value $text -Encoding ASCII -ErrorAction Stop
        # Fresh counter: first run = now, 0 runs so far.
        Set-Content -LiteralPath $RegFixCounter -Value @((Get-Date).ToUniversalTime().ToString('o'), 0) -Encoding ASCII -ErrorAction Stop
        Write-Log "Wrote retry helper $RegFixScript (pending: $($Pending -join ', '); registry: $([bool]$AdminHost))"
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
            At                 = (Get-Date).AddMinutes($RegFixFirstRunDelayMinutes)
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
            Description = 'Re-tries missing post-imaging installs (iCAM; Office and Print In City when the USB is present) and re-applies the iCAM server registry values until they are done.'
            Force       = $true
            ErrorAction = 'Stop'
        }
        Register-ScheduledTask @registerParams | Out-Null
        Write-Log "Registered scheduled task $RegFixTaskName (at startup and every $RegFixIntervalMinutes minutes, first timed run in $RegFixFirstRunDelayMinutes minutes) with Register-ScheduledTask."
        return $true
    } catch {
        Write-Log "Register-ScheduledTask failed: $($_.Exception.Message). Trying schtasks.exe."
    }

    # ---- fallback: schtasks.exe ----
    # schtasks.exe cannot put two triggers on one task, so this uses two tasks:
    # the main one repeating every 15 minutes, plus <name>-Startup for the startup run.
    # (The helper removes both.) The path must not contain spaces here.
    $tr = 'powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File ' + $RegFixScript
    $startTime = (Get-Date).AddMinutes($RegFixFirstRunDelayMinutes).ToString('HH:mm')
    $null = & schtasks.exe /Create /TN $RegFixTaskName /TR $tr /SC MINUTE /MO $RegFixIntervalMinutes /ST $startTime /RU SYSTEM /RL HIGHEST /F 2>&1
    if ($LASTEXITCODE -ne 0) {
        Write-Log "ERROR: schtasks.exe could not create $RegFixTaskName (exit code $LASTEXITCODE). No retry task is in place."
        return $false
    }
    Write-Log "Registered scheduled task $RegFixTaskName (every $RegFixIntervalMinutes minutes from $startTime) with schtasks.exe."
    $null = & schtasks.exe /Create /TN ($RegFixTaskName + '-Startup') /TR $tr /SC ONSTART /RU SYSTEM /RL HIGHEST /F 2>&1
    if ($LASTEXITCODE -eq 0) {
        Write-Log "Registered startup task $RegFixTaskName-Startup with schtasks.exe."
    } else {
        Write-Log "Warning: could not create the startup task (exit code $LASTEXITCODE). The 15-minute task still covers it."
    }
    return $true
}

# ---------------------------------------------------------------------------
# Final summary (log block + JSON) and exit
# ---------------------------------------------------------------------------
function Complete-Script {
    $failed = @($script:Results.Keys | Where-Object { ($script:Results[$_].Status -eq 'Failed') -and ($_ -ne 'Rename') })
    $code = 0
    if ($ExitNonZeroOnComponentFailure -and ($failed.Count -gt 0)) { $code = 1 }
    if ($script:RenameFailed) { $code = 1 }

    Write-Log '===== Summary ====='
    Write-Log "Computer: $OldName -> target name: $NewName   Serial: $Serial   Role: $Role   Script version: $ScriptVersion"
    $usbText = '(none)'
    if ($UsbRoot) { $usbText = "$UsbRoot ($($script:UsbRootMethod))" }
    Write-Log "Imaging USB folder: $usbText"
    foreach ($k in $script:Results.Keys) {
        $r = $script:Results[$k]
        $codeText = ''
        if ($null -ne $r.ExitCode) { $codeText = " exit code $($r.ExitCode)" }
        $rb = ''
        if ($r.RebootNeeded) { $rb = ' [reboot needed]' }
        Write-Log ("  {0,-12} {1,-16}{2}{3}  {4}" -f $k, $r.Status, $codeText, $rb, $r.Detail)
    }
    Write-Log "Restart: $RestartOutcome"
    Write-Log "Retry task: $RetryOutcome"
    Write-Log "Exit code: $code"
    Write-Log "Logs: $LogDir (main log, per-component logs, Office-ODT, Office-OSPP, iCAM MSI log, summary JSON). Legacy copy of the main log: $LegacyLogFile"

    try {
        $summary = [ordered]@{
            scriptVersion      = $ScriptVersion
            computerNameBefore = $OldName
            targetName         = $NewName
            serial             = $Serial
            role               = $Role
            location           = $Location
            startedUtc         = $StartedUtc.ToString('o')
            finishedUtc        = (Get-Date).ToUniversalTime().ToString('o')
            usbRoot            = $UsbRoot
            usbRootMethod      = $script:UsbRootMethod
            components         = $script:Results
            restart            = $RestartOutcome
            retryTask          = $RetryOutcome
            exitCode           = $code
            logDir             = $LogDir
        }
        $json = $summary | ConvertTo-Json -Depth 6
        [System.IO.File]::WriteAllText($SummaryJson, $json, (New-Object System.Text.UTF8Encoding($false)))
        Write-Log "Summary JSON written to $SummaryJson"
    } catch {
        Write-Log "ERROR writing the summary JSON: $($_.Exception.Message)"
    }
    Write-Log '===== Script finished ====='
    exit $code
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
$StartedUtc      = (Get-Date).ToUniversalTime()
$OldName         = $env:COMPUTERNAME
$NewName         = ''
$Serial          = ''
$Role            = '(not in table)'
$Location        = ''
$UsbRoot         = ''
$RestartOutcome  = 'Not needed'
$RetryOutcome    = 'Not needed'
$script:RenameFailed = $false

foreach ($d in @($LogDir, $WorkRoot)) {
    if (-not (Test-Path -LiteralPath $d)) { try { New-Item -Path $d -ItemType Directory -Force | Out-Null } catch { } }
}

# Serial number and role are looked up first so that the log header can show them.
$SerialError = ''
try {
    $Serial = (Get-CimInstance -ClassName Win32_BIOS -ErrorAction Stop).SerialNumber
    if ($Serial) { $Serial = $Serial.Trim() }
} catch {
    $SerialError = $_.Exception.Message
}
$Device = $DeviceTable | Where-Object { $_.Serial -eq $Serial } | Select-Object -First 1
if ($Device) { $Role = $Device.Role; $Location = $Device.Location }

Write-Log '===== Script started (v4) ====='
$osText = ''
try { $osText = (Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop).Caption } catch { }
Write-Log "Header: computer=$OldName serial=$Serial role=$Role script version=$ScriptVersion"
Write-Log "Run as: $([Security.Principal.WindowsIdentity]::GetCurrent().Name)   PowerShell: $($PSVersionTable.PSVersion)   OS: $osText"
Write-Log "Logs: $LogFile (also copied line by line to $LegacyLogFile)"
if ($SerialError) { Write-Log "ERROR reading the BIOS serial number: $SerialError" }

if ($RestartMode -ne 'Script' -and $RestartMode -ne 'None') {
    Write-Log "Unknown RestartMode '$RestartMode'. Using 'Script'."
    $RestartMode = 'Script'
}
Write-Log "Restart mode: $RestartMode"

# 1. Serial number and role
Write-Log '--- Step 1: preflight ---'
Write-Log "BIOS serial number: $Serial"
if (-not $Device) {
    Write-Log "Serial $Serial is not in the table. No changes made. No restart."
    Complete-Script
}
if ($Device.Role -eq 'SKIP' -or $Device.Name -eq 'TBC') {
    Write-Log "Serial $Serial has no computer name yet (TBC). No changes made. No restart."
    Complete-Script
}

$NewName = $Device.Name.Trim()
Write-Log "Matched: Name=$NewName Role=$($Device.Role) Location=$($Device.Location)"

# Which components apply to this PC
$Plan = [ordered]@{}
$Plan['Office']      = @{ Switch = $InstallOffice;          Roles = $OfficeInstallRoles }
$Plan['ICam']        = @{ Switch = $InstallICamWorkstation; Roles = $ICamInstallRoles }
$Plan['PrintInCity'] = @{ Switch = $InstallPrintInCity;     Roles = $PicInstallRoles }
$Apply = @{}
foreach ($k in $Plan.Keys) {
    $Apply[$k] = $false
    if (-not $Plan[$k].Switch) {
        Add-ComponentResult -Name $k -Status 'Skipped' -Detail 'Switched off in the settings.'
    } elseif ($Plan[$k].Roles -notcontains $Role) {
        Add-ComponentResult -Name $k -Status 'Skipped' -Detail "Role $Role is not in this component's role list ($($Plan[$k].Roles -join ', '))."
    } else {
        $Apply[$k] = $true
    }
}
$AnyComponent = $Apply['Office'] -or $Apply['ICam'] -or $Apply['PrintInCity']

# USB detection. Office and Print In City need it, so wait a little for it; iCAM can use the internet.
if ($AnyComponent) {
    $waitSec = 0
    if ($Apply['Office'] -or $Apply['PrintInCity']) { $waitSec = $UsbWaitSeconds }
    $found = Find-UsbRoot $waitSec
    if ($found) {
        $UsbRoot = $found
        Write-Log "Installer root used: $UsbRoot (found by: $($script:UsbRootMethod))"
        foreach ($s in $UsbExpectedSubfolders) {
            $present = Test-Path -LiteralPath ($UsbRoot + '\' + $s) -PathType Container
            Write-Log "  $UsbRoot\$s present: $present"
        }
    } else {
        Write-Log 'WARNING: no Deepfreeze folder was found on any drive. Office and Print In City cannot be installed now; iCAM will use the internet download.'
    }
}
$freeGB = Get-FreeSpaceGB $env:SystemDrive
Write-Log "Free space on $($env:SystemDrive): $freeGB GB"
if ($AnyComponent) { $null = Wait-ForMsiIdle 'preflight' }

# 2. Office
Write-Log '--- Step 2: Office ---'
if ($Apply['Office']) { Install-Office -UsbRoot $UsbRoot }
# 3. iCAM Workstation Control Client
Write-Log '--- Step 3: iCAM Workstation Control Client ---'
if ($Apply['ICam']) { Install-ICamWorkstation -UsbRoot $UsbRoot }
# 4. Print In City
Write-Log '--- Step 4: Print In City ---'
if ($Apply['PrintInCity']) { Install-PrintInCity -UsbRoot $UsbRoot }

# 5. iCAM registry settings (CLIENT PCs only) - no restart happens in this step
Write-Log '--- Step 5: iCAM registry values ---'
$AdminHost = ''
$ValuesOk  = $true
if ($Device.Role -eq 'CLIENT') {
    $script:CurrentLog = $LogDir + '\iCAM.log'
    if ($NewName -match '^(LBE-WV-L\d{3})-') {
        $AdminHost = "$($Matches[1])-201"
        Write-Log "Site admin PC: $AdminHost"
        Set-ICamValues $AdminHost
        $ValuesOk = Test-ICamValues $AdminHost
        if ($ValuesOk) {
            Write-Log 'Both registry values read back correctly in both registry views.'
            Add-ComponentResult -Name 'Registry' -Status 'Success' -Detail "ServerAddress and Server IP = $AdminHost in both registry views."
        } else {
            Write-Log 'Registry values did NOT read back correctly.'
            Add-ComponentResult -Name 'Registry' -Status 'Failed' -Detail 'The registry values did not read back correctly.'
        }
    } else {
        $ValuesOk = $false
        Add-ComponentResult -Name 'Registry' -Status 'Failed' -Detail "Could not work out the site code from $NewName. Registry not changed."
    }
    $script:CurrentLog = $null
} else {
    Add-ComponentResult -Name 'Registry' -Status 'Skipped' -Detail "Role is $($Device.Role): iCAM registry settings are for CLIENT PCs only."
}

# 6. Verification (read-only)
Write-Log '--- Step 6: verification ---'
$ClientMatch = $null
if ($Apply['ICam']) {
    $ClientMatch = Get-ICamClientMatch
    if ($ClientMatch) { Write-Log "iCAM Workstation Control Client looks installed: $ClientMatch" }
    else { Write-Log 'iCAM Workstation Control Client was NOT detected in the uninstall lists.' }
}
if ($Apply['Office']) {
    $c2r = Get-OfficeC2RInfo
    if ($c2r) { Write-Log "Office ClickToRun: ProductReleaseIds=$($c2r.ProductReleaseIds) Version=$($c2r.VersionToReport)" }
    else { Write-Log 'Office ClickToRun configuration not found.' }
}
if ($Apply['PrintInCity']) {
    $pic = Get-PicMatch
    if ($pic) { Write-Log "Print In City installed: $pic" } else { Write-Log 'Print In City was NOT found in the uninstall lists.' }
}

# 7. Retry task: anything failed or missing (the retry only fixes what is listed here)
Write-Log '--- Step 7: retry task ---'
$Pending = @()
if ($Apply['Office'] -and ($script:Results['Office'].Status -eq 'Failed')) { $Pending += 'Office' }
if ($Apply['ICam'] -and (-not $ClientMatch)) { $Pending += 'ICam' }
if ($Apply['PrintInCity'] -and ($script:Results['PrintInCity'].Status -eq 'Failed')) { $Pending += 'PrintInCity' }
$NeedRegistryRetry = ($AdminHost -ne '') -and (-not $ValuesOk)
if (($Pending.Count -gt 0) -or $NeedRegistryRetry) {
    $retryHost = ''
    if ($AdminHost) { $retryHost = $AdminHost }
    Write-Log "Scheduling the retry task $RegFixTaskName. Still to fix: $($Pending -join ', ')$(if ($NeedRegistryRetry) { ' + registry values' })."
    if (Register-ICamRegFix $retryHost $Pending) {
        $RetryOutcome = "Registered ($RegFixTaskName). Pending: $($Pending -join ', ')$(if ($NeedRegistryRetry) { ' + registry' })"
        Write-Log 'Retry task is in place. It removes itself once everything it was asked to fix is done. Office and Print In City are only retried when the USB is in.'
    } else {
        $RetryOutcome = 'FAILED to register'
        Write-Log 'WARNING: the retry task could not be set up. The missing items may need installing by hand.'
    }
} else {
    Write-Log 'Nothing is missing. No retry task needed.'
}

# 8. Rename
Write-Log '--- Step 8: rename ---'
$RenameDone = $false
if ($env:COMPUTERNAME -ieq $NewName) {
    Write-Log "Computer is already named $NewName. No rename needed."
    Add-ComponentResult -Name 'Rename' -Status 'Skipped' -Detail "Already named $NewName."
} else {
    try {
        Rename-Computer -NewName $NewName -Force -ErrorAction Stop
        $RenameDone = $true
        Write-Log "Renamed $env:COMPUTERNAME to $NewName. A restart is needed for the new name to take effect."
        Add-ComponentResult -Name 'Rename' -Status 'Success' -Detail "$OldName -> $NewName (restart needed)." -RebootNeeded $true
    } catch {
        $script:RenameFailed = $true
        Write-Log "ERROR renaming computer: $($_.Exception.Message). No restart."
        Add-ComponentResult -Name 'Rename' -Status 'Failed' -Detail $_.Exception.Message
    }
}

# 9. Restart - the very last step, once, if the rename actually happened OR any installer
#    reported that a reboot is needed (exit code 1641 or 3010)
Write-Log '--- Step 9: restart ---'
$RestartReasons = @()
if ($RenameDone) { $RestartReasons += 'the computer was renamed' }
foreach ($k in @('Office', 'ICam', 'PrintInCity')) {
    if ($script:Results.Contains($k) -and $script:Results[$k].RebootNeeded) { $RestartReasons += "$k asked for a reboot" }
}

if ($script:RenameFailed) {
    $RestartOutcome = 'No restart: the rename failed.'
    if ($RestartReasons.Count -gt 0) { Write-Log "Note: a reboot is needed ($($RestartReasons -join '; ')). It happens at the next restart." }
    Write-Log $RestartOutcome
    Complete-Script
}
if ($RestartReasons.Count -eq 0) {
    $RestartOutcome = 'Not needed: the name already matched and no installer asked for a reboot.'
    Write-Log "Nothing changed the computer name and no installer asked for a reboot, so no restart is needed."
    Complete-Script
}

if ($RestartMode -eq 'None') {
    $RestartOutcome = "Needed ($($RestartReasons -join '; ')) but RestartMode is 'None'."
    Write-Log "RestartMode is 'None'. Not restarting. A restart is still needed ($($RestartReasons -join '; ')); leave it to Deep Freeze Cloud or an administrator."
    Complete-Script
}

Write-Log "Checking that no installers or other restarts are in progress (up to $RestartWaitMaxSeconds seconds)."
$Quiet = Wait-ForQuietSystem
if ((-not $Quiet) -and (-not $RestartIfStillBusy)) {
    $RestartOutcome = "Needed ($($RestartReasons -join '; ')) but not done: the system is still busy."
    Write-Log "Not restarting because the system is still busy. A restart is still needed ($($RestartReasons -join '; ')); leave it to Deep Freeze Cloud or an administrator."
    Complete-Script
}
if (-not $Quiet) { Write-Log 'RestartIfStillBusy is on, so restarting anyway.' }

Write-Log "Restart needed because: $($RestartReasons -join '; ')."
$ShutdownOutput = & shutdown.exe /r /t $RestartDelaySeconds /c "Post-imaging: applying new computer name / installs" 2>&1
$ShutdownCode = $LASTEXITCODE
if ($ShutdownCode -eq 0) {
    $RestartOutcome = "Scheduled in $RestartDelaySeconds seconds ($($RestartReasons -join '; '))."
    Write-Log "Restart scheduled in $RestartDelaySeconds seconds."
} elseif ($ShutdownCode -eq 1190) {
    $RestartOutcome = 'Already scheduled by something else (shutdown.exe error 1190); no second restart scheduled.'
    Write-Log 'A restart or shutdown was already scheduled by something else (shutdown.exe error 1190). Not scheduling a second one.'
} else {
    $RestartOutcome = "shutdown.exe returned error $ShutdownCode; no restart was scheduled and one is still needed."
    Write-Log "shutdown.exe returned error $ShutdownCode ($ShutdownOutput). No restart was scheduled; a restart is still needed."
}
Complete-Script
