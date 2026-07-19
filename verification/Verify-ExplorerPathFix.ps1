<#
.SYNOPSIS
    GMFC-29 delayed-check verification — Explorer folder-path resolution.

.DESCRIPTION
    Confirms that Explorer rows on DESKTOP-A3FQ9A0 resolve to real folder paths
    rather than falling back to a placeholder.

    Two corrections vs. the version originally posted on GMFC-29:

    1. DriveRoot resolution. The original defaulted $CsvPath via
       `Get-Content 'C:\GMFC\state\drive_root.txt'`. That file does not exist on
       DESKTOP-A3FQ9A0, so the default expanded to a bare relative path and
       Import-Csv failed before any check ran. This uses the same
       "G:\My Drive.lnk" resolution pattern as Collect-WindowActivity.ps1.

    2. Failure token. The original searched for "(desktop/unknown)". After the
       GMFC-29 fix that string is never emitted, so the original script would
       report PASS unconditionally — including on a machine where resolution was
       completely broken. The genuine failure token is now "(unresolved)":
       a folder window (CabinetWClass/ExploreWClass) whose path could not be
       resolved via Shell.Windows(). "(desktop)" and "(taskbar)" are NOT
       failures — they are correct labels for non-folder Explorer windows,
       which have no path to resolve.

       The legacy token is still counted, so this script also works against
       pre-fix data.
#>
param(
    [string]$CsvPath,
    [int]$LookbackDays = 1,
    [string]$Machine = 'DESKTOP-A3FQ9A0'
)

if (-not $CsvPath) {
    $sh = New-Object -ComObject WScript.Shell
    $lnkPath = 'G:\My Drive.lnk'
    if (Test-Path $lnkPath) {
        $DriveRoot = $sh.CreateShortcut($lnkPath).TargetPath
    } else {
        $DriveRoot = 'G:\My Drive'
    }
    $CsvPath = Join-Path $DriveRoot ("AgentWorkspace\time_audit\logs\activity_{0}.csv" -f (Get-Date -Format 'yyyy-MM'))
}

if (-not (Test-Path $CsvPath)) {
    Write-Host "ERROR - CSV not found: $CsvPath" -ForegroundColor Red
    exit 2
}

Write-Host "CSV:      $CsvPath"
Write-Host "Machine:  $Machine"
Write-Host "Lookback: $LookbackDays day(s)"
Write-Host ""

$cutoff = (Get-Date).AddDays(-$LookbackDays)
$rows = Import-Csv $CsvPath | Where-Object {
    $_.MachineName -eq $Machine -and
    $_.ProcessName -eq 'explorer' -and
    $_.Date -and
    [datetime]::Parse($_.Date) -ge $cutoff
}

if ($rows.Count -eq 0) {
    Write-Host "INCONCLUSIVE - no Explorer rows for $Machine in window; re-run after Explorer usage" -ForegroundColor Yellow
    exit 3
}

# Genuine failures: a folder window we could not resolve, plus the legacy token.
$bad = $rows | Where-Object {
    $_.WindowTitle -match '\(unresolved\)' -or $_.WindowTitle -match '\(desktop/unknown\)'
}
# Correctly-resolved folder paths.
$resolved = $rows | Where-Object { $_.WindowTitle -match '^Explorer: [A-Za-z]:\\' }
# Correctly-labelled non-folder shell surfaces (not failures).
# Anchored so the legacy "(desktop/unknown)" token is not also counted here.
$nonFolder = $rows | Where-Object { $_.WindowTitle -match '\((desktop|taskbar)\)|\(shell: ' }

Write-Host "Explorer rows:        $($rows.Count)"
Write-Host "  resolved paths:     $($resolved.Count)"
Write-Host "  non-folder (ok):    $($nonFolder.Count)"
Write-Host "  UNRESOLVED (fail):  $($bad.Count)"
Write-Host ""
Write-Host "Label breakdown:"
$rows | Group-Object {
    if ($_.WindowTitle -match '^Explorer: [A-Za-z]:\\') { '<resolved path>' } else { $_.WindowTitle }
} | Sort-Object Count -Descending | Select-Object Count, Name -First 12 | Format-Table -AutoSize

if ($bad.Count -eq 0) {
    Write-Host "PASS - 0 of $($rows.Count) Explorer rows unresolved in the last $LookbackDays day(s)" -ForegroundColor Green
    exit 0
} else {
    Write-Host "FAIL - $($bad.Count) of $($rows.Count) Explorer rows unresolved:" -ForegroundColor Red
    $bad | Select-Object Date, Time, WindowTitle -First 20 | Format-Table -AutoSize
    exit 1
}
