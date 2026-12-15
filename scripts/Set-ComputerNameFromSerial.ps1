<#
  Post-imaging rename and iCAM client configuration  (version 2)
  Run as a Deep Freeze Cloud post-imaging task (runs as SYSTEM, no domain credentials needed).

  What it does
  1. Reads the BIOS serial number and looks it up in the table below.
  2. On library customer PCs (Role CLIENT), points the iCAM Cafe Client and Print Client
     at the site's admin PC (same site code, ending -201). The values are written to both
     the 64-bit registry view and the WOW6432Node (32-bit) view, because the iCAM client
     may be a 32-bit program.
  3. If the iCAM client does not look installed yet, or the values do not read back
     correctly, it registers a scheduled task (LBE-iCAM-RegFix) that keeps re-applying the
     values until the client is installed and the values are correct (see "Retry task").
  4. Renames the PC.
  5. Restarts ONCE, at the very end, and only if the rename actually happened. Before it
     restarts it waits (up to about 10 minutes) for other installers to finish.

  Restart rules
  - Every other step is finished before any restart is considered.
  - No restart if the name already matched or nothing changed.
  - $RestartMode = 'Script' : this script restarts the PC itself (default).
  - $RestartMode = 'None'   : this script never restarts; it only logs that a restart is
                              needed, so Deep Freeze Cloud or an admin can do it.
  - If someone else has already scheduled a restart, shutdown.exe returns error 1190 and
    this script does not schedule a second one.

  Retry task
  The task runs a small helper, C:\ProgramData\LBE\iCAM-RegFix.ps1, at startup and every
  15 minutes as SYSTEM. The helper removes its own task and files once the iCAM client is
  detected AND both values read back correctly. It gives up after 7 days or about 700 runs.
  IMPORTANT: on a Frozen Deep Freeze PC, every change (the registry values, the helper, the
  scheduled task) is lost on reboot. This script therefore needs the PC to be Thawed, or in
  a maintenance period, when it runs.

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

# How the script decides that the iCAM client "looks installed": any program in the
# Windows uninstall list whose DisplayName matches one of these wildcard patterns.
# This is a best guess, not a confirmed product fact. Edit it if the real product name
# is different (see Programs and Features on a PC that already has the client).
$ICamUninstallPatterns = @('*Cafe Client*', '*Print Client*', '*Insight Media*', '*iCAM*')

# Retry task settings
$RegFixTaskName        = 'LBE-iCAM-RegFix'
$RegFixDir             = 'C:\ProgramData\LBE'
$RegFixScript          = Join-Path $RegFixDir 'iCAM-RegFix.ps1'
$RegFixCounter         = Join-Path $RegFixDir 'iCAM-RegFix.counter'
$RegFixIntervalMinutes = 15
$RegFixGiveUpDays      = 7
$RegFixGiveUpRuns      = 700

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
# iCAM registry re-apply helper. Written by Set-ComputerNameFromSerial.ps1.
# Runs as SYSTEM from the scheduled task. Removes itself once the iCAM client is detected
# and both registry values read back correctly, or after the give-up limit.
$AdminHost      = '%%ADMINHOST%%'
$TaskName       = '%%TASKNAME%%'
$Patterns       = @(%%PATTERNS%%)
$GiveUpDays     = %%GIVEUPDAYS%%
$GiveUpRuns     = %%GIVEUPRUNS%%
$LogFile        = '%%LOGFILE%%'
$HelperFile     = $MyInvocation.MyCommand.Path
$CounterFile    = '%%COUNTER%%'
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

Set-Values
$valuesOk = Test-Values
$client   = Get-ClientMatch

if ($client) { Write-Log "iCAM client detected: $client" } else { Write-Log 'iCAM client not detected yet.' }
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
            ExecutionTimeLimit         = (New-TimeSpan -Minutes 10)
        }
        $settings = New-ScheduledTaskSettingsSet @settingsParams
        $registerParams = @{
            TaskName    = $RegFixTaskName
            Action      = $action
            Trigger     = @($atStart, $repeat)
            Principal   = $principal
            Settings    = $settings
            Description = 'Re-applies the iCAM server registry values until the iCAM client is installed.'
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
Write-Log '===== Script started (v2) ====='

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

# 2. iCAM registry settings (library customer PCs only) - no restart happens in this step
if ($Device.Role -eq 'CLIENT') {
    if ($NewName -match '^(LBE-WV-L\d{3})-') {
        $AdminHost = "$($Matches[1])-201"
        Write-Log "Site admin PC: $AdminHost"

        Set-ICamValues $AdminHost
        $ValuesOk    = Test-ICamValues $AdminHost
        $ClientMatch = Get-ICamClientMatch

        if ($ClientMatch) { Write-Log "iCAM client looks installed: $ClientMatch" }
        else { Write-Log 'iCAM client was NOT detected in the uninstall lists.' }
        if ($ValuesOk) { Write-Log 'Both registry values read back correctly in both registry views.' }
        else { Write-Log 'Registry values did NOT read back correctly.' }

        # 3. Schedule the retry if the client is missing or the values are not right
        if ((-not $ClientMatch) -or (-not $ValuesOk)) {
            Write-Log "Scheduling the retry task $RegFixTaskName so the values are re-applied later."
            if (Register-ICamRegFix $AdminHost) {
                Write-Log 'Retry task is in place. It removes itself once the client is detected and the values are correct.'
            } else {
                Write-Log 'WARNING: the retry task could not be set up. The iCAM values may need applying by hand.'
            }
        } else {
            Write-Log 'iCAM client detected and values correct. No retry task needed.'
        }
    } else {
        Write-Log "Could not work out the site code from $NewName. Registry not changed."
    }
} else {
    Write-Log "Role is $($Device.Role): iCAM registry settings not applied, no retry task."
}

# 4. Rename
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
        exit 1
    }
}

# 5. Restart - the very last step, once, and only if the rename actually happened
if (-not $RenameDone) {
    Write-Log 'Nothing changed the computer name, so no restart is needed.'
    Write-Log '===== Script finished ====='
    exit 0
}

if ($RestartMode -eq 'None') {
    Write-Log "RestartMode is 'None'. Not restarting. A restart is still needed for the new name; leave it to Deep Freeze Cloud or an administrator."
    Write-Log '===== Script finished ====='
    exit 0
}

Write-Log "Checking that no installers or other restarts are in progress (up to $RestartWaitMaxSeconds seconds)."
$Quiet = Wait-ForQuietSystem
if ((-not $Quiet) -and (-not $RestartIfStillBusy)) {
    Write-Log 'Not restarting because the system is still busy. A restart is still needed for the new name; leave it to Deep Freeze Cloud or an administrator.'
    Write-Log '===== Script finished ====='
    exit 0
}
if (-not $Quiet) { Write-Log 'RestartIfStillBusy is on, so restarting anyway.' }

$ShutdownOutput = & shutdown.exe /r /t $RestartDelaySeconds /c "Applying new computer name $NewName" 2>&1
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
