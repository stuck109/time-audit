# Get-ActivitySummary.ps1
# Weekly aggregator — runs every Monday 08:00 via scheduled task
# Outputs: (1) markdown summary to G:\My Drive\AgentWorkspace\time_audit\summaries\
#          (2) Windows Toast notification

param(
    [string]$LogPath     = "G:\My Drive\AgentWorkspace\time_audit\logs",
    [string]$SummaryPath = "G:\My Drive\AgentWorkspace\time_audit\summaries",
    [int]$DaysBack       = 7
)

$cutoff    = (Get-Date).AddDays(-$DaysBack).Date
$weekLabel = $cutoff.ToString("yyyy-MM-dd") + "_to_" + (Get-Date).ToString("yyyy-MM-dd")

# --- Load logs ---
$csvFiles = Get-ChildItem -Path $LogPath -Filter "activity_*.csv" -ErrorAction SilentlyContinue

if (-not $csvFiles) {
    Write-Host "No activity logs found in $LogPath"
    exit
}

$rows = $csvFiles | ForEach-Object {
    Import-Csv $_.FullName
} | Where-Object {
    $_.Date -and ([datetime]$_.Date) -ge $cutoff -and $_.DurationSeconds -match '^\d+$'
}

if (-not $rows) {
    Write-Host "No data in the last $DaysBack days."
    exit
}

# --- Filter junk ---
# Blocklist: system/lock screen processes that are never work activity
$blocklist = @(
    'PickerHost', 'LockApp', 'LogonUI', 'fontdrvhost', 'dwm', 'Idle'
)
# Cap: single sessions over 90 min are implausible foreground focus (lock screen, stuck window, notification dialog)
$capSeconds = 90 * 60

$rows = $rows | Where-Object {
    $_.ProcessName -notin $blocklist -and [int]$_.DurationSeconds -le $capSeconds
}

if (-not $rows) {
    Write-Host "No data after filtering."
    exit
}

# --- Compute stats ---

# By app
$byApp = $rows |
    Group-Object ProcessName |
    ForEach-Object {
        $totalSec = ($_.Group | Measure-Object -Property DurationSeconds -Sum).Sum
        [PSCustomObject]@{
            Process    = $_.Name
            Hours      = [math]::Round($totalSec / 3600, 2)
            Sessions   = $_.Count
        }
    } | Sort-Object Hours -Descending | Select-Object -First 10

# By machine
$byMachine = $rows |
    Group-Object MachineName |
    ForEach-Object {
        $totalSec = ($_.Group | Measure-Object -Property DurationSeconds -Sum).Sum
        [PSCustomObject]@{
            Machine    = $_.Name
            Hours      = [math]::Round($totalSec / 3600, 2)
        }
    } | Sort-Object Hours -Descending

# Top window titles
$byTitle = $rows |
    Group-Object WindowTitle |
    ForEach-Object {
        $totalSec = ($_.Group | Measure-Object -Property DurationSeconds -Sum).Sum
        [PSCustomObject]@{
            Title    = $_.Name
            Minutes  = [math]::Round($totalSec / 60, 1)
        }
    } | Where-Object { $_.Minutes -ge 5 } |
    Sort-Object Minutes -Descending |
    Select-Object -First 20

# Context switch estimate (sessions < 2 min)
$shortSessions = ($rows | Where-Object { [int]$_.DurationSeconds -lt 120 }).Count
$totalSessions = $rows.Count
$switchPct     = if ($totalSessions -gt 0) { [math]::Round(($shortSessions / $totalSessions) * 100, 1) } else { 0 }

# Total tracked hours
$totalHours = [math]::Round(($rows | Measure-Object -Property DurationSeconds -Sum).Sum / 3600, 1)

# --- Build markdown ---
$md = @"
# GMFC Time Audit — $weekLabel

**Total tracked time:** $totalHours hrs across $totalSessions focus sessions  
**Context switch index:** $switchPct% of sessions under 2 min  

---

## Time by Application (top 10)

| App | Hours | Sessions |
|-----|-------|----------|
$(($byApp | ForEach-Object { "| $($_.Process) | $($_.Hours) | $($_.Sessions) |" }) -join "`n")

---

## Time by Machine

| Machine | Hours |
|---------|-------|
$(($byMachine | ForEach-Object { "| $($_.Machine) | $($_.Hours) |" }) -join "`n")

---

## Top Window Titles (>5 min)

| Title | Minutes |
|-------|---------|
$(($byTitle | ForEach-Object { 
    $t = $_.Title -replace '\|', '-'
    if ($t.Length -gt 80) { $t = $t.Substring(0,77) + "..." }
    "| $t | $($_.Minutes) |"
}) -join "`n")

---

## Context Switch Index

$shortSessions of $totalSessions sessions were under 2 minutes ($switchPct%).  
$(if ($switchPct -gt 40) { "> **High fragmentation detected.** Consider blocking focused work time." } 
  elseif ($switchPct -gt 25) { "> Moderate context switching. Worth reviewing top switch triggers." }
  else { "> Context switching looks healthy." })

---
*Generated: $(Get-Date -Format "yyyy-MM-dd HH:mm") by Get-ActivitySummary.ps1*
"@

# --- Write markdown ---
if (-not (Test-Path $SummaryPath)) {
    New-Item -ItemType Directory -Path $SummaryPath -Force | Out-Null
}

$mdFile = Join-Path $SummaryPath ("summary_$weekLabel.md")
$md | Out-File -FilePath $mdFile -Encoding UTF8
Write-Host "Summary written to: $mdFile"

# --- Toast notification ---
[Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime] | Out-Null
[Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom.XmlDocument, ContentType = WindowsRuntime]          | Out-Null

$toastXml = @"
<toast>
  <visual>
    <binding template="ToastGeneric">
      <text>GMFC Weekly Time Audit</text>
      <text>$totalHours hrs tracked | $switchPct% context switches | Top app: $($byApp[0].Process)</text>
      <text>Summary saved to AgentWorkspace</text>
    </binding>
  </visual>
</toast>
"@

$xml = New-Object Windows.Data.Xml.Dom.XmlDocument
$xml.LoadXml($toastXml)
$toast = [Windows.UI.Notifications.ToastNotification]::new($xml)
[Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier("GMFC Time Audit").Show($toast)

Write-Host "Toast notification sent."
