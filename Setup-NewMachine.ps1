# Setup-NewMachine.ps1
# Run once as admin on any new or re-imaged machine
# Detects Drive root, copies executor scripts, unblocks, creates startup shortcut
# Logs all actions to C:\GMFC\setup.log

#Requires -RunAsAdministrator

$LogPath = "C:\GMFC\setup.log"
$LocalScriptsDir = "C:\GMFC\scripts"
$LandmarkRelPath = "AgentWorkspace\time_audit\ps_scripts\Collect-WindowActivity.ps1"
$SoTRelPath = "AgentWorkspace\time_audit\ps_scripts"
$CollectorScript  = "Collect-WindowActivity.ps1"
$WatchdogScript   = "Watch-ActivityHeartbeat.ps1"
$SummaryScript    = "Get-ActivitySummary.ps1"
$RegisterScript   = "Register-ActivityTasks.ps1"
$VBSName          = "Launch-Logger.vbs"
$StartupLnk = "$env:APPDATA\Microsoft\Windows\Start Menu\Programs\Startup\GMFC-WindowActivityLogger.lnk"

function Write-Log {
    param([string]$Message)
    $entry = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') - $Message"
    Add-Content -Path $LogPath -Value $entry
    Write-Host $entry
}

# --- Init ---
if (-not (Test-Path $LocalScriptsDir)) {
    New-Item -ItemType Directory -Path $LocalScriptsDir -Force | Out-Null
}
$LocalStateDir = 'C:\GMFC\state'
New-Item -ItemType Directory -Path $LocalStateDir -Force | Out-Null
Write-Log "=== Setup-NewMachine.ps1 started on $env:COMPUTERNAME ==="
Write-Log "Ensured: $LocalStateDir"

# --- Detect Drive root ---
Write-Log "Scanning drives for GMFC Drive landmark..."
$DriveRoot = $null
$sh = New-Object -ComObject WScript.Shell
$lnkPath = "G:\My Drive.lnk"
$resolvedLnkRoot = $null
if (Test-Path $lnkPath) {
    try {
        $resolvedLnkRoot = $sh.CreateShortcut($lnkPath).TargetPath
        Write-Log ".lnk resolved: $lnkPath -> $resolvedLnkRoot"
    } catch {
        Write-Log "WARNING: Failed to resolve .lnk: $lnkPath"
    }
}
foreach ($drive in (Get-PSDrive -PSProvider FileSystem | Where-Object { $_.Root -match '^[A-Z]:\\$' })) {
    $candidate = Join-Path $drive.Root $LandmarkRelPath
    if (Test-Path $candidate) {
        $DriveRoot = $drive.Root
        Write-Log "Drive root detected: $DriveRoot (landmark found at $candidate)"
        break
    }
    $candidate2 = Join-Path $drive.Root "My Drive" | Join-Path -ChildPath $LandmarkRelPath
    if (Test-Path $candidate2) {
        $DriveRoot = Join-Path $drive.Root "My Drive"
        Write-Log "Drive root detected: $DriveRoot (landmark found at $candidate2)"
        break
    }
    if ($resolvedLnkRoot) {
        $candidate3 = Join-Path $resolvedLnkRoot $LandmarkRelPath
        if (Test-Path $candidate3) {
            $DriveRoot = $resolvedLnkRoot
            Write-Log "Drive root detected: $DriveRoot (landmark found at $candidate3 via .lnk resolution)"
            break
        }
    }
}
if (-not $DriveRoot) {
    Write-Log "ERROR: Could not detect Drive root. Is Google Drive mounted and synced? Aborting."
    exit 1
}

$SoTDir = Join-Path $DriveRoot $SoTRelPath

# --- Copy executor scripts ---
Write-Log "Copying executor scripts from SoT: $SoTDir"
foreach ($file in @($CollectorScript, $WatchdogScript, $SummaryScript, $RegisterScript, $VBSName)) {
    $src = Join-Path $SoTDir $file
    $dst = Join-Path $LocalScriptsDir $file
    if (-not (Test-Path $src)) {
        Write-Log "ERROR: SoT file not found: $src. Aborting."
        exit 1
    }
    Copy-Item $src $dst -Force
    Write-Log "Copied: $src -> $dst"
}

# --- Unblock scripts ---
Write-Log "Unblocking executor scripts..."
foreach ($file in @($CollectorScript, $WatchdogScript, $SummaryScript, $RegisterScript, $VBSName)) {
    $path = Join-Path $LocalScriptsDir $file
    $before = Get-Item $path -Stream Zone.Identifier -ErrorAction SilentlyContinue
    Unblock-File $path
    $after = Get-Item $path -Stream Zone.Identifier -ErrorAction SilentlyContinue
    if ($before -and -not $after) {
        Write-Log "Unblocked (Zone.Identifier removed): $path"
    } elseif (-not $before) {
        Write-Log "Already unblocked (no Zone.Identifier): $path"
    } else {
        Write-Log "WARNING: Zone.Identifier may still be present on: $path"
    }
}

# --- Create startup shortcut ---
Write-Log "Creating startup shortcut: $StartupLnk"
$shell = New-Object -ComObject WScript.Shell
$lnk = $shell.CreateShortcut($StartupLnk)
$lnk.TargetPath = "C:\Windows\System32\wscript.exe"
$lnk.Arguments = "`"$LocalScriptsDir\$VBSName`""
$lnk.WorkingDirectory = $LocalScriptsDir
$lnk.Save()

# Verify
$verify = $shell.CreateShortcut($StartupLnk)
Write-Log "Shortcut target:  $($verify.TargetPath)"
Write-Log "Shortcut args:    $($verify.Arguments)"
Write-Log "Shortcut workdir: $($verify.WorkingDirectory)"

# --- Kill any stale logger instances ---
Write-Log "Checking for stale logger processes..."
Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object {
    $_.CommandLine -match 'Collect-WindowActivity\.ps1'
} | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
Write-Log "Stale collector processes terminated (if any)."

# --- Launch logger ---
Write-Log "Launching logger via VBS..."
Start-Process "wscript.exe" -ArgumentList "`"$LocalScriptsDir\$VBSName`""
Start-Sleep -Seconds 35
$running = Get-Process powershell -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq "" -and $_.Id -ne $PID }
if ($running) {
    Write-Log "Logger running: PID(s) $($running.Id -join ', ')"
} else {
    Write-Log "WARNING: No hidden powershell found after launch — logger may have failed to start"
}

# --- Register scheduled tasks ---
Write-Log "Registering scheduled tasks..."
$registerScript = Join-Path $LocalScriptsDir "Register-ActivityTasks.ps1"
if (Test-Path $registerScript) {
    & $registerScript
    Write-Log "Tasks registered."
} else {
    Write-Log "WARNING: Register-ActivityTasks.ps1 not found at $registerScript — run manually."
}

# --- Done ---
Write-Log "=== Setup complete. Log: $LogPath ==="
Write-Log "NOTE: Reboot to confirm startup shortcut and watchdog task fire reliably at logon."
