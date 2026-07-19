# Requires -RunAsAdministrator
# Register-ActivityTasks.ps1
# Run once as admin — registers scheduled tasks for new architecture
# Collector (Collect-WindowActivity.ps1) is NOT registered here —
# it launches via VBS startup shortcut (Launch-Logger.vbs)

$scriptsDir = 'C:\GMFC\scripts'

# --- Task 1: Watchdog (every 15 min) ---
$watchdogAction = New-ScheduledTaskAction `
    -Execute 'powershell.exe' `
    -Argument "-ExecutionPolicy Bypass -WindowStyle Hidden -NonInteractive -File `"$scriptsDir\Watch-ActivityHeartbeat.ps1`""

$watchdogTrigger = New-ScheduledTaskTrigger `
    -RepetitionInterval (New-TimeSpan -Minutes 15) `
    -Once `
    -At (Get-Date)

$watchdogSettings = New-ScheduledTaskSettingsSet `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 2) `
    -MultipleInstances IgnoreNew `
    -StartWhenAvailable

Register-ScheduledTask `
    -TaskName 'GMFC-ActivityWatchdog' `
    -Action $watchdogAction `
    -Trigger $watchdogTrigger `
    -Settings $watchdogSettings `
    -RunLevel Highest `
    -Force

Write-Host "Registered: GMFC-ActivityWatchdog (every 15 min)"

# --- Task 2: Weekly Summary (Monday 08:00) ---
$summaryAction = New-ScheduledTaskAction `
    -Execute 'powershell.exe' `
    -Argument "-ExecutionPolicy Bypass -WindowStyle Hidden -NonInteractive -File `"$scriptsDir\Get-ActivitySummary.ps1`""

$summaryTrigger = New-ScheduledTaskTrigger `
    -Weekly `
    -DaysOfWeek Monday `
    -At '08:00'

$summarySettings = New-ScheduledTaskSettingsSet `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 5) `
    -StartWhenAvailable

Register-ScheduledTask `
    -TaskName 'GMFC-WeeklyActivitySummary' `
    -Action $summaryAction `
    -Trigger $summaryTrigger `
    -Settings $summarySettings `
    -RunLevel Highest `
    -Force

Write-Host "Registered: GMFC-WeeklyActivitySummary (Mondays 08:00)"
Write-Host ""
Write-Host "Done. Collector startup shortcut must be deployed separately via Setup-NewMachine.ps1"