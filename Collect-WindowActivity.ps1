# Collect-WindowActivity.ps1
# Passive window activity logger — replaces Watch-WindowActivity.ps1
# Runs headless at logon via VBS launcher (30s delay)
# Logs foreground window changes to monthly CSV on Google Drive
# Two machines: GMFC (G:\My Drive\) and DESKTOP-A3FQ9A0 (D:\GMFCdata\Drive\)

# --- Resolve Drive root via .lnk shortcut ---
$sh = New-Object -ComObject WScript.Shell
$lnkPath = "G:\My Drive.lnk"
if (Test-Path $lnkPath) {
    $DriveRoot = $sh.CreateShortcut($lnkPath).TargetPath
} else {
    $DriveRoot = "G:\My Drive"
}

$BasePath       = Join-Path $DriveRoot 'AgentWorkspace\time_audit\logs'
$HeartbeatDir   = 'C:\GMFC\state'
$HeartbeatFile  = Join-Path $HeartbeatDir 'collector-heartbeat.txt'
$ErrorLogFile   = Join-Path $BasePath 'collector-error.log'
$IdleThresholdSec = 120

# --- Helper: log errors ---
function Write-ErrorLog {
    param([string]$Message)
    try {
        $entry = "[{0}] {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
        Add-Content -Path $ErrorLogFile -Value $entry -Encoding UTF8 -ErrorAction SilentlyContinue
    } catch { }
}

# --- Wait for Google Drive path (poll 5s, max 120s) ---
$waited = 0
while (-not (Test-Path $BasePath) -and $waited -lt 120) {
    Start-Sleep -Seconds 5
    $waited += 5
}
if (-not (Test-Path $BasePath)) {
    try { $null = New-Item -ItemType Directory -Path $BasePath -Force -ErrorAction Stop } catch { }
}
if (-not (Test-Path $BasePath)) {
    Write-ErrorLog "FATAL: Drive path not available after 120s wait: $BasePath"
    exit 1
}

# --- Win32 API surface ---
Add-Type @"
using System;
using System.Runtime.InteropServices;
using System.Text;
public class WinAPI {
    [DllImport("user32.dll")]
    public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")]
    public static extern int GetWindowText(IntPtr hWnd, StringBuilder text, int count);
    [DllImport("user32.dll")]
    public static extern int GetClassName(IntPtr hWnd, StringBuilder name, int count);
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
    [StructLayout(LayoutKind.Sequential)]
    public struct LASTINPUTINFO {
        public uint cbSize;
        public uint dwTime;
    }
    [DllImport("user32.dll")]
    public static extern bool GetLastInputInfo(ref LASTINPUTINFO plii);
    [DllImport("kernel32.dll")]
    public static extern ulong GetTickCount64();
}
"@

# --- Shell COM re-initialization ---
function Initialize-ShellCOM {
    try {
        $global:State.Shell = New-Object -ComObject Shell.Application
    } catch {
        Write-ErrorLog "Shell COM re-init failed: $_"
    }
}

# --- Explorer path resolution ---
function Get-ExplorerPath {
    param([IntPtr]$Hwnd)
    try {
        foreach ($window in $global:State.Shell.Windows()) {
            try {
                # HWND arrives from COM as Int64. The old [int] cast would throw
                # OverflowException on a handle above 2^31; the outer catch swallowed
                # it as a COM failure and triggered a spurious re-init.
                if ([int64]$window.HWND -eq [int64]$Hwnd) {
                    $loc = $window.LocationURL
                    if ($loc) {
                        return [Uri]::UnescapeDataString($loc) -replace '^file:///', '' -replace '/', '\'
                    }
                }
            } catch { }
        }
    } catch {
        # Shell COM failure — re-initialize
        Initialize-ShellCOM
    }
    return $null
}

# --- Explorer window classification ---
# explorer.exe owns far more than folder windows: the taskbar (Shell_TrayWnd),
# the desktop (Progman/WorkerW), and assorted shell UI. Only folder windows
# (CabinetWClass/ExploreWClass) ever appear in Shell.Windows(), so a $null path
# for the others is the CORRECT answer, not a lookup failure. The old code
# labelled both cases "(desktop/unknown)", which hid a small genuine resolution
# bug inside a large benign one -- 227 of 508 July rows, 84% of them a single
# 10s poll tick (taskbar clicks and Alt-Tab transits).
# Branching on window class keeps the two distinguishable.
function Get-ExplorerLabel {
    param([IntPtr]$Hwnd)

    $cn = New-Object System.Text.StringBuilder 256
    [WinAPI]::GetClassName($Hwnd, $cn, 256) | Out-Null
    $class = $cn.ToString()

    switch -Regex ($class) {
        '^(CabinetWClass|ExploreWClass)$' {
            $path = Get-ExplorerPath -Hwnd $Hwnd
            if (-not $path) {
                # Shell.Windows() can lag a folder window that was just opened.
                # Re-init and retry once before conceding a genuine miss.
                Initialize-ShellCOM
                $path = Get-ExplorerPath -Hwnd $Hwnd
            }
            if ($path) { return "Explorer: $path" }
            return "Explorer: (unresolved)"
        }
        '^(Progman|WorkerW)$'                      { return "Explorer: (desktop)" }
        '^(Shell_TrayWnd|Shell_SecondaryTrayWnd)$' { return "Explorer: (taskbar)" }
        default                                    { return "Explorer: (shell: $class)" }
    }
}

# --- COM document path resolution ---
function Get-ComDocumentPath {
    param([string]$ComProgId, [scriptblock]$PathBlock)
    try {
        $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject($ComProgId)
        return & $PathBlock $app
    } catch {
        return $null
    }
}

# --- Active window detection ---
function Get-ActiveWindow {
    $hwnd = [WinAPI]::GetForegroundWindow()

    $procId = 0
    [WinAPI]::GetWindowThreadProcessId($hwnd, [ref]$procId) | Out-Null
    try {
        $procName = (Get-Process -Id $procId -ErrorAction Stop).Name
    } catch {
        $procName = "unknown"
    }

    if ($procName -in @("explorer", "Explorer")) {
        $title = Get-ExplorerLabel -Hwnd $hwnd
    } elseif ($procName -eq "EXCEL") {
        $path = Get-ComDocumentPath 'Excel.Application' { param($a) $a.ActiveWorkbook.FullName }
        $title = if ($path) { "Excel: $path" } else {
            $sb = New-Object System.Text.StringBuilder 256
            [WinAPI]::GetWindowText($hwnd, $sb, 256) | Out-Null
            $sb.ToString()
        }
    } elseif ($procName -eq 'WINWORD') {
        $path = Get-ComDocumentPath 'Word.Application' { param($a) $a.ActiveDocument.FullName }
        $title = if ($path) { "Word: $path" } else {
            $sb = New-Object System.Text.StringBuilder 256
            [WinAPI]::GetWindowText($hwnd, $sb, 256) | Out-Null
            $sb.ToString()
        }
    } else {
        $sb = New-Object System.Text.StringBuilder 256
        [WinAPI]::GetWindowText($hwnd, $sb, 256) | Out-Null
        $title = $sb.ToString()
        if (-not $title) { $title = "($procName - no title)" }
    }

    return @{ Title = $title; Process = $procName }
}

# --- CSV write with retry ---
function Write-Entry {
    param($Timestamp, $Application, $Title, $Duration)
    $cleanTitle = $Title -replace '"', "'" -replace ',', ';'
    $cleanApp   = $Application -replace '"', "'" -replace ',', ';'
    $row = '"{0}","{1}","{2}","{3}","{4}","{5}","{6}",{7}' -f `
        $Timestamp.ToString("yyyy-MM-dd HH:mm:ss"),
        $Timestamp.ToString("yyyy-MM-dd"),
        $Timestamp.ToString("HH:mm"),
        $Timestamp.DayOfWeek.ToString(),
        $env:COMPUTERNAME,
        $cleanApp,
        $cleanTitle,
        $Duration

    # Per-machine filename (GMFC-34): each machine owns a distinct append target, so Drive
    # never has two divergent versions of one logical file to reconcile. Without the machine
    # component, both machines create the month's file independently at rollover -- a
    # create-create conflict Drive cannot merge, leaving the loser stranded as "... (1).csv".
    $csvFile = Join-Path $BasePath ("activity_" + (Get-Date -Format "yyyy-MM") + "_" + $env:COMPUTERNAME + ".csv")

    # Create CSV with header if it doesn't exist
    if (-not (Test-Path $csvFile)) {
        try {
            "Timestamp,Date,Time,DayOfWeek,MachineName,ProcessName,WindowTitle,DurationSeconds" |
                Out-File -FilePath $csvFile -Encoding UTF8 -ErrorAction Stop
        } catch {
            Write-ErrorLog "CSV header creation failed: $_"
        }
    }

    # Write row with single retry
    try {
        Add-Content -Path $csvFile -Value $row -Encoding UTF8 -ErrorAction Stop
    } catch {
        Start-Sleep -Seconds 1
        try {
            Add-Content -Path $csvFile -Value $row -Encoding UTF8 -ErrorAction Stop
        } catch {
            Write-ErrorLog "CSV write failed after retry: $_"
        }
    }
}

# --- Idle detection (GetLastInputInfo) ---
# Distinguishes "no window switch because focused work" from "no window switch because stepped away."
# TickCount64, not TickCount -- the 32-bit version wraps every ~49.7 days of uptime and would
# produce one garbage idle reading whenever that happens to land.
function Get-IdleSeconds {
    $lii = New-Object WinAPI+LASTINPUTINFO
    $lii.cbSize = [System.Runtime.InteropServices.Marshal]::SizeOf($lii)
    [WinAPI]::GetLastInputInfo([ref]$lii) | Out-Null
    $nowTick = [WinAPI]::GetTickCount64()
    return [math]::Max(0, ($nowTick - $lii.dwTime) / 1000)
}

# --- Heartbeat ---
function Write-Heartbeat {
    try {
        [System.IO.File]::WriteAllText($HeartbeatFile, (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ"))
    } catch { }
}

# --- State ---
$global:State = @{
    Shell       = New-Object -ComObject Shell.Application
    LastTitle   = ""
    LastProcess = ""
    LastSeen    = Get-Date
    IdleFlushed = $false
}

# --- Wake handler (PowerModeChanged) ---
try {
    Register-ObjectEvent -InputObject ([Microsoft.Win32.SystemEvents]) `
        -EventName 'PowerModeChanged' `
        -Action {
            if ($Event.SourceEventArgs.Mode -eq [Microsoft.Win32.PowerModes]::Resume) {
                try {
                    Start-Sleep -Seconds 3
                    $global:State.Shell = New-Object -ComObject Shell.Application
                    $global:State.LastTitle = ""
                    $global:State.IdleFlushed = $false
                } catch {
                    Write-ErrorLog "Wake handler error: $_"
                }
            }
        } | Out-Null
} catch {
    Write-ErrorLog "Failed to register wake handler: $_"
}

# --- Ensure heartbeat directory exists ---
if (-not (Test-Path $HeartbeatDir)) {
    try { $null = New-Item -ItemType Directory -Path $HeartbeatDir -Force -ErrorAction Stop } catch {
        Write-ErrorLog "Failed to create heartbeat directory: $_"
    }
}

# --- Main loop with cleanup ---
try {
    while ($true) {
        try {
            $now     = Get-Date
            $idleSec = Get-IdleSeconds
            $active  = Get-ActiveWindow
            $title, $process = $active.Title, $active.Process

            if ($title -ne $global:State.LastTitle) {
                if ($global:State.LastTitle -ne "" -and -not $global:State.IdleFlushed) {
                    $duration = [int]($now - $global:State.LastSeen).TotalSeconds
                    Write-Entry -Timestamp $global:State.LastSeen -Application $global:State.LastProcess -Title $global:State.LastTitle -Duration $duration
                }
                $global:State.LastTitle, $global:State.LastProcess, $global:State.LastSeen = $title, $process, $now
                $global:State.IdleFlushed = $false
            }
            elseif ($idleSec -ge $IdleThresholdSec -and -not $global:State.IdleFlushed) {
                # Same window, but no input for $IdleThresholdSec+ -- truncate to when input actually stopped.
                # Clamp (not skip) when duration rounds to zero/negative -- this happens when idle starts
                # almost immediately after a title change, since LastSeen only resolves to a 10s poll
                # boundary. Skipping the write here was the actual bug: IdleFlushed still flipped to
                # $true on the line below regardless, so the flag was right but the row never got written.
                $idleStarted = $now.AddSeconds(-$idleSec)
                $duration = [math]::Max(0, [int]($idleStarted - $global:State.LastSeen).TotalSeconds)
                Write-Entry -Timestamp $global:State.LastSeen -Application $global:State.LastProcess -Title $global:State.LastTitle -Duration $duration
                $global:State.IdleFlushed = $true
            }
            elseif ($global:State.IdleFlushed -and $idleSec -lt $IdleThresholdSec) {
                # Input resumed on the same window -- start a fresh segment, don't re-claim the gap
                $global:State.LastSeen = $now.AddSeconds(-$idleSec)
                $global:State.IdleFlushed = $false
            }

            Write-Heartbeat

        } catch {
            Write-ErrorLog "Main loop error: $_"
        }

        Start-Sleep -Seconds 10
    }
} finally {
    # Flush pending row on exit (Ctrl+C or termination)
    if ($global:State.LastTitle -ne "") {
        $duration = [int]((Get-Date) - $global:State.LastSeen).TotalSeconds
        Write-Entry -Timestamp $global:State.LastSeen -Application $global:State.LastProcess -Title $global:State.LastTitle -Duration $duration
    }
    # Delete heartbeat file
    if (Test-Path $HeartbeatFile) {
        Remove-Item -Path $HeartbeatFile -Force -ErrorAction SilentlyContinue
    }
}