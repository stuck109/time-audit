# GMFC-36 deploy + GMFC-34 step 3 (July merge).
# Run AFTER the collector has been stopped. Safe to re-run.
# Does not delete anything.

param(
    # Defaults are production. Overridden by the dry run to exercise this exact script
    # against throwaway copies first.
    [string]$Repo     = 'C:\GMFC\git-staging\time-audit-ops',
    [string]$Scripts  = 'C:\GMFC\scripts',
    [string]$DriveLog = 'D:\GMFCdata\Drive\AgentWorkspace\time_audit\logs',
    [string]$LocalLog = 'C:\GMFC\logs',
    [switch]$SkipCollectorCheck
)

$ErrorActionPreference = 'Stop'
$Archive  = Join-Path $DriveLog 'archive'
$Target   = "activity_2026-07_$env:COMPUTERNAME.csv"
$Header   = 'Timestamp,Date,Time,DayOfWeek,MachineName,ProcessName,WindowTitle,DurationSeconds'

function Assert-CollectorStopped {
    $hb = 'C:\GMFC\state\collector-heartbeat.txt'
    if (Test-Path $hb) {
        $age = ([DateTime]::UtcNow - [DateTime]::Parse((Get-Content $hb -Raw).Trim(), `
            [Globalization.CultureInfo]::InvariantCulture, `
            [Globalization.DateTimeStyles]::AssumeUniversal -bor [Globalization.DateTimeStyles]::AdjustToUniversal)).TotalSeconds
        if ($age -lt 30) {
            throw "Collector still running (heartbeat ${age}s old). Stop it first, or the merge races its appends."
        }
        "  heartbeat age ${age}s - collector stopped"
    } else {
        "  heartbeat absent - collector stopped"
    }
}

Write-Host "`n=== 0. Preconditions ===" -ForegroundColor Cyan
if ($SkipCollectorCheck) { "  (dry run - collector check skipped)" } else { Assert-CollectorStopped }

Write-Host "`n=== 1. Local log directory ===" -ForegroundColor Cyan
if (-not (Test-Path $LocalLog)) { $null = New-Item -ItemType Directory -Path $LocalLog -Force }
"  $LocalLog exists: $(Test-Path $LocalLog)"

Write-Host "`n=== 2. Merge July into the local append target ===" -ForegroundColor Cyan
# Sources, in the order their rows were produced.
$sources = @(
    (Join-Path $DriveLog 'activity_2026-07.csv')   # pre-GMFC-34 desktop history
    (Join-Path $DriveLog $Target)                  # post-GMFC-34, on Drive
    (Join-Path $LocalLog $Target)                  # post-GMFC-36, if the watchdog beat us to a restart
) | Where-Object { Test-Path $_ }

$sets = @()
foreach ($s in $sources) {
    $rows = @(Import-Csv $s)
    if ($rows.Count -eq 0) { "  $(Split-Path $s -Leaf): empty, skipped"; continue }
    $bad = @($rows | Where-Object { $_.MachineName -ne $env:COMPUTERNAME })
    if ($bad.Count -gt 0) { throw "$(Split-Path $s -Leaf) contains $($bad.Count) rows from another machine - stopping." }
    $sets += [pscustomobject]@{
        Path  = $s
        Rows  = $rows
        First = [datetime]$rows[0].Timestamp
        Last  = [datetime]$rows[-1].Timestamp
    }
    "  $(Split-Path $s -Leaf): $($rows.Count) rows  $($rows[0].Timestamp) -> $($rows[-1].Timestamp)"
}

# Refuse to merge overlapping sources rather than silently deduping. Rows sharing a
# Timestamp/Process/Title triple are plausibly genuine distinct sessions at 1s resolution
# (see GMFC-34, 2026-07-19), so collapsing them would destroy real data to fix an
# unproven problem. Disjointness is the precondition that makes concat correct.
for ($i = 0; $i -lt $sets.Count - 1; $i++) {
    if ($sets[$i + 1].First -le $sets[$i].Last) {
        throw ("Sources overlap: {0} ends {1}, {2} starts {3}. Concat would duplicate rows. Stopping." -f `
            (Split-Path $sets[$i].Path -Leaf), $sets[$i].Last, (Split-Path $sets[$i+1].Path -Leaf), $sets[$i+1].First)
    }
}
"  disjoint: yes"

$expected = 0
foreach ($set in $sets) { $expected += $set.Rows.Count }
$merged   = Join-Path $LocalLog $Target
$tmp      = "$merged.building"

# Concatenate raw data lines, preserving each source's exact bytes. Import-Csv/Export-Csv
# would re-quote and could alter the on-disk form; these files are already schema-identical.
$out = New-Object System.Collections.Generic.List[string]
$out.Add($Header)
foreach ($set in $sets) {
    $lines = Get-Content $set.Path
    if ($lines[0] -notmatch '^\W*Timestamp,') { throw "$($set.Path): unexpected header '$($lines[0])'" }
    $out.AddRange([string[]]($lines | Select-Object -Skip 1 | Where-Object { $_.Trim() -ne '' }))
}
# UTF-8 WITH BOM, matching every sibling activity_*.csv and what the collector's own
# Out-File -Encoding UTF8 produces on create. Writing it BOM-less read back correctly on
# this machine, but silently changing the encoding convention of a data file during a bug
# fix is how the next person loses a day -- and GMFC-38 is a standing reminder of what BOM
# surprises cost here. Match the neighbours.
[System.IO.File]::WriteAllLines($tmp, $out, (New-Object System.Text.UTF8Encoding $true))

$check = @(Import-Csv $tmp)
if ($check.Count -ne $expected) { throw "Merged row count $($check.Count) != expected $expected" }
# Timestamps are parsed tolerantly. activity_2026-07.csv line 28 is 94 NUL bytes followed
# by an otherwise complete row (2026-07-05 22:04:13) -- the signature of an interrupted
# append, and incidental corroboration for this very ticket. It is carried through
# byte-for-byte rather than repaired: cleaning it is a data change outside GMFC-36's
# scope, and the row content is not lost, only unparseable by name to a strict reader.
# Reported here so it stays visible instead of being quietly tolerated.
function Get-OrderStats {
    param($Rows)
    $ts = New-Object System.Collections.Generic.List[datetime]
    $unparseable = 0
    foreach ($row in $Rows) {
        $parsed = [datetime]::MinValue
        if ([datetime]::TryParse($row.Timestamp, [ref]$parsed)) { $ts.Add($parsed) } else { $unparseable++ }
    }
    $backsteps = 0
    for ($i = 1; $i -lt $ts.Count; $i++) { if ($ts[$i] -lt $ts[$i-1]) { $backsteps++ } }
    [pscustomobject]@{ Unparseable = $unparseable; Backsteps = $backsteps }
}

# The invariant is that the merge introduces no disorder -- NOT that the result is
# perfectly ordered. The sources are not: activity_2026-07.csv contains one row stepping
# 74s backwards (07-18 22:02:42 after 22:03:56), which is evidence of some other bug and
# is deliberately preserved rather than sorted away. Sorting the output, as the plan
# originally suggested, would have silently erased that evidence.
$srcStats = @($sets | ForEach-Object { Get-OrderStats $_.Rows })
$srcUnparseable = 0; $srcBacksteps = 0
foreach ($st in $srcStats) { $srcUnparseable += $st.Unparseable; $srcBacksteps += $st.Backsteps }
$mergedStats = Get-OrderStats $check

"  torn rows carried through : $($mergedStats.Unparseable) (sources: $srcUnparseable)"
"  backward time steps       : $($mergedStats.Backsteps) (sources: $srcBacksteps)"
if ($mergedStats.Unparseable -ne $srcUnparseable) { throw 'Merge changed the torn-row count' }
if ($mergedStats.Backsteps -gt $srcBacksteps) { throw 'Merge introduced new out-of-order rows' }
if (@($check | Where-Object { $_.DurationSeconds -notmatch '^\d+$' }).Count -gt 0) { throw 'Non-numeric duration in merged file' }

Move-Item -LiteralPath $tmp -Destination $merged -Force
"  merged -> $merged"
"  rows: $($check.Count)  $($check[0].Timestamp) -> $($check[-1].Timestamp)"

Write-Host "`n=== 3. Archive the superseded flat July file ===" -ForegroundColor Cyan
$flat = Join-Path $DriveLog 'activity_2026-07.csv'
if (Test-Path $flat) {
    if (-not (Test-Path $Archive)) { $null = New-Item -ItemType Directory -Path $Archive -Force }
    $dest = Join-Path $Archive 'activity_2026-07.csv'
    # Only move once its rows are provably contained in the merged file.
    $flatRows = @(Import-Csv $flat).Count
    if ($check.Count -lt $flatRows) { throw "Merged file has fewer rows ($($check.Count)) than $flat ($flatRows). Not archiving." }
    Move-Item -LiteralPath $flat -Destination $dest -Force
    "  moved to $dest  (not deleted)"
} else {
    "  already archived"
}

Write-Host "`n=== 4. Deploy scripts to the live path ===" -ForegroundColor Cyan
foreach ($f in @('Collect-WindowActivity.ps1', 'Watch-ActivityHeartbeat.ps1')) {
    Copy-Item -LiteralPath (Join-Path $Repo $f) -Destination (Join-Path $Scripts $f) -Force
    $a = git -C $Repo hash-object (Join-Path $Repo $f)
    $b = git -C $Repo hash-object (Join-Path $Scripts $f)
    "  $f  repo=$($a.Substring(0,8))  live=$($b.Substring(0,8))  match=$($a -eq $b)"
}

Write-Host "`n=== 5. Parse check the deployed copies ===" -ForegroundColor Cyan
foreach ($f in @('Collect-WindowActivity.ps1', 'Watch-ActivityHeartbeat.ps1')) {
    $errs = $null
    [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $Scripts $f), [ref]$null, [ref]$errs) | Out-Null
    "  $f  parse errors: $($errs.Count)"
    if ($errs.Count -gt 0) { throw "$f failed to parse after deploy" }
}

Write-Host "`nDeploy staged. Collector not yet restarted." -ForegroundColor Green
"Next: wait for heartbeat age > 120s, then  Start-ScheduledTask -TaskName 'GMFC-ActivityWatchdog'"
"Drive SoT is deliberately NOT updated yet - that happens last, after validation."
