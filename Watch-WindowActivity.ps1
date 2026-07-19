# Watch-WindowActivity.ps1
# Passive always-on window activity logger
# - 10-second polling interval
# - Resolves File Explorer windows to actual folder path via Shell COM
# - Resolves Excel windows to full workbook path via HWND match + filesystem search
# - Logs foreground window title + process + machine name + duration to monthly CSV
# Deploy via startup shortcut (%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\)

param(
    [string]$LogPath = "",
    [int]$IntervalSeconds = 10
)

if (-not $LogPath) {
    $sh = New-Object -ComObject WScript.Shell
    $lnkPath = "G:\My Drive.lnk"
    if (Test-Path $lnkPath) {
        $DriveRoot = $sh.CreateShortcut($lnkPath).TargetPath
    } else {
        $DriveRoot = "G:\My Drive"
    }
    $LogPath = "$DriveRoot\AgentWorkspace\time_audit\logs"
}

Write-Host "[CP1] Script started - $(Get-Date)" -ForegroundColor Cyan

$MachineName = $env:COMPUTERNAME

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
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
}
"@

Write-Host "[CP2] Add-Type complete" -ForegroundColor Cyan

# --- Shell COM object for Explorer folder resolution ---
$shell = New-Object -ComObject Shell.Application

Write-Host "[CP3] Shell COM instantiated" -ForegroundColor Cyan

function Get-ExplorerPath {
    try {
        $hwnd = [WinAPI]::GetForegroundWindow()
        foreach ($window in $shell.Windows()) {
            try {
                if ($window.HWND -eq [int]$hwnd) {
                    $loc = $window.LocationURL
                    if ($loc) {
                        return [Uri]::UnescapeDataString($loc) -replace '^file:///', '' -replace '/', '\'
                    }
                }
            } catch { }
        }
    } catch { }
    return $null
}

# Cache: avoid repeated filesystem searches for the same filename
$script:ExcelPathCache = @{}

function Get-ExcelPath {
    # Resolves the foreground Excel window to a full file path.
    # Strategy: match foreground HWND to a Get-Process EXCEL entry via MainWindowHandle,
    # extract filename from the window title, then search known project roots on disk.
    # Results are cached by filename to avoid repeated recursive searches.
    # Works correctly with any number of open instances. No COM or ROT dependency.
    param([IntPtr]$Hwnd)
    try {
        $proc = Get-Process EXCEL -ErrorAction SilentlyContinue |
                Where-Object { $_.MainWindowHandle -eq $Hwnd }
        if (-not $proc) { return $null }

        # Strip " - Excel" and " - Protected View - Excel" suffixes
        $filename = $proc.MainWindowTitle `
            -replace '\s*-\s*Protected View\s*-\s*Excel\s*$', '' `
            -replace '\s*-\s*Excel\s*$', ''
        if (-not $filename) { return $null }

        # Return cached result if available
        if ($script:ExcelPathCache.ContainsKey($filename)) {
            return $script:ExcelPathCache[$filename]
        }

        # Search known project roots — ordered by likelihood, stops on first hit
        $roots = @(
            "D:\GMFCdata\Drive\Forestry Consulting",
            "G:\My Drive\Forestry Consulting"
        )
        foreach ($root in $roots) {
            if (-not (Test-Path $root)) { continue }
            $hit = Get-ChildItem -Path $root -Filter $filename -Recurse `
                       -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($hit) {
                $script:ExcelPathCache[$filename] = $hit.FullName
                return $hit.FullName
            }
        }
        # Cache negative result to avoid repeated failed searches
        $script:ExcelPathCache[$filename] = $null
    } catch { }
    return $null
}

# --- Setup output directory and CSV ---
# Wait up to 60s for the log path to become available (Drive mount delay at logon)
$waited = 0
Write-Host "[CP4] Entering Drive wait loop - qualifier: $(Split-Path $LogPath -Qualifier)" -ForegroundColor Cyan
while (-not (Test-Path (Split-Path $LogPath -Qualifier)) -and $waited -lt 60) {
    Start-Sleep -Seconds 5
    $waited += 5
}
Write-Host "[CP5] Drive wait loop exited - waited: $waited s - TestPath result: $(Test-Path (Split-Path $LogPath -Qualifier))" -ForegroundColor Cyan

if (-not (Test-Path $LogPath)) {
    try {
        $null = New-Item -ItemType Directory -Path $LogPath -Force -ErrorAction Stop
        Write-Host "[CP5b] Created log directory: $LogPath" -ForegroundColor Cyan
    } catch {
        Write-Host "[CP5c] Failed to create log directory: $_" -ForegroundColor Red
        throw
    }
}

# Verify directory exists before proceeding
if (-not (Test-Path $LogPath)) {
    Write-Host "[CP5d] ERROR: Log directory still does not exist after creation attempt" -ForegroundColor Red
    throw "Log directory creation failed"
}

$CsvFile = Join-Path $LogPath ("activity_" + (Get-Date -Format "yyyy-MM") + ".csv")

if (-not (Test-Path $CsvFile)) {
    "Timestamp,Date,Time,DayOfWeek,MachineName,ProcessName,WindowTitle,DurationSeconds" |
        Out-File -FilePath $CsvFile -Encoding UTF8
}

Write-Host "[CP6] CSV init complete: $CsvFile" -ForegroundColor Cyan

# --- State ---
$lastTitle   = ""
$lastProcess = ""
$lastSeen    = Get-Date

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
        $folderPath = Get-ExplorerPath
        $title = if ($folderPath) { "Explorer: $folderPath" } else { "Explorer: (desktop/unknown)" }
    } elseif ($procName -eq "EXCEL") {
        $excelPath = Get-ExcelPath -Hwnd $hwnd
        $title = if ($excelPath) { "Excel: $excelPath" } else {
            # Fall back to window title (filename only) if COM resolution fails
            $sb = New-Object System.Text.StringBuilder 256
            [WinAPI]::GetWindowText($hwnd, $sb, 256) | Out-Null
            $t = $sb.ToString()
            if (-not $t) { "($procName - no title)" } else { $t }
        }
    } else {
        $sb = New-Object System.Text.StringBuilder 256
        [WinAPI]::GetWindowText($hwnd, $sb, 256) | Out-Null
        $title = $sb.ToString()
        if (-not $title) { $title = "($procName - no title)" }
    }

    return @{ Title = $title; Process = $procName }
}

function Write-Entry {
    param($Timestamp, $Process, $Title, $Duration)
    $cleanTitle   = $Title   -replace '"', "'" -replace ',', ';'
    $cleanProcess = $Process -replace '"', "'" -replace ',', ';'
    $row = "{0},{1},{2},{3},{4},{5},{6},{7}" -f `
        $Timestamp.ToString("yyyy-MM-dd HH:mm:ss"),
        $Timestamp.ToString("yyyy-MM-dd"),
        $Timestamp.ToString("HH:mm"),
        $Timestamp.DayOfWeek,
        $MachineName,
        $cleanProcess,
        $cleanTitle,
        $Duration
    Add-Content -Path $CsvFile -Value $row -Encoding UTF8
}

# --- Main loop ---
while ($true) {
    Write-Host "[CP7] Main loop iteration - $(Get-Date)" -ForegroundColor Cyan
    $now    = Get-Date
    $active = Get-ActiveWindow

    $title   = $active.Title
    $process = $active.Process

    if ($title -ne $lastTitle -or $process -ne $lastProcess) {
        if ($lastTitle -ne "") {
            $duration = [int]($now - $lastSeen).TotalSeconds
            Write-Entry -Timestamp $lastSeen -Process $lastProcess -Title $lastTitle -Duration $duration
        }
        $lastTitle   = $title
        $lastProcess = $process
        $lastSeen    = $now
    }

    Start-Sleep -Seconds $IntervalSeconds
}
