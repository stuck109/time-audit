# GMFC-36 functional test.
# Extracts the real Write-Entry and the real sync block from the shipped scripts and
# runs them against scratch directories. Tests the shipped text, not a reimplementation.

$ErrorActionPreference = 'Stop'
$repo    = 'C:\GMFC\git-staging\time-audit-ops'
$scratch = $PSScriptRoot
$local   = Join-Path $scratch 'localogs'
$drive   = Join-Path $scratch 'drivelogs'

foreach ($d in @($local, $drive)) {
    if (Test-Path $d) { Remove-Item $d -Recurse -Force }
    $null = New-Item -ItemType Directory -Path $d -Force
}

# ---------- Part 1: Write-Entry against a local dir ----------
$src = Get-Content (Join-Path $repo 'Collect-WindowActivity.ps1') -Raw
$ast = [System.Management.Automation.Language.Parser]::ParseInput($src, [ref]$null, [ref]$null)
$fn  = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Write-Entry' }, $true)
if (-not $fn) { throw 'Write-Entry not found' }

$LocalLogDir = $local
function Write-ErrorLog { param([string]$Message) Write-Host "  [errorlog] $Message" }
Invoke-Expression $fn.Extent.Text

Write-Entry -Timestamp ([datetime]'2026-07-19 14:00:00') -Application 'WINWORD' -Title 'Some, "quoted" doc' -Duration 10
Write-Entry -Timestamp ([datetime]'2026-07-19 14:00:10') -Application 'brave'   -Title 'Normal title'      -Duration 20

$expected = "activity_2026-07_$env:COMPUTERNAME.csv"
$csv = Join-Path $local $expected
"PART 1 - Write-Entry"
"  target exists     : $(Test-Path $csv)  ($expected)"
"  wrote into Drive? : $((Get-ChildItem $drive -File).Count -gt 0)  (must be False)"
$rows = Import-Csv $csv
"  rows              : $($rows.Count)"
"  columns           : $($rows[0].PSObject.Properties.Name -join ',')"
"  MachineName       : $($rows[0].MachineName)"
"  sanitised title   : $($rows[0].WindowTitle)"
"  durations numeric : $(($rows | Where-Object { $_.DurationSeconds -notmatch '^\d+$' }).Count -eq 0)"
$hdr = (Get-Content $csv -TotalCount 1)
"  header match      : $($hdr -eq 'Timestamp,Date,Time,DayOfWeek,MachineName,ProcessName,WindowTitle,DurationSeconds')"
$b = [System.IO.File]::ReadAllBytes($csv)[0..2]
"  leading bytes     : $($b -join ' ')  (239 187 191 = BOM)"

# seed an error log to exercise the rename path
'[2026-07-19 14:00:00] seeded test entry' | Out-File (Join-Path $local 'collector-error.log') -Encoding UTF8

# ---------- Part 2: the real sync block, paths overridden ----------
$wd = Get-Content (Join-Path $repo 'Watch-ActivityHeartbeat.ps1') -Raw
$start = $wd.IndexOf('# --- 5. Publish local logs to Drive')
if ($start -lt 0) { throw 'sync block not found' }
$block = $wd.Substring($start)
# Every brace inside the sync block is indented; the first column-0 '}' closes the
# outer script's try. Cut there.
$block = [regex]::Split($block, '(?m)^\}\s*$')[0]

# Override only the two paths; every other line runs verbatim.
$block = $block.Replace("`$LocalLogDir = 'C:\GMFC\logs'", "`$LocalLogDir = '$local'")
$block = $block -replace "(?m)^\s*\`$shell = New-Object.*$",   "        `$shell = `$null"
$block = $block -replace "(?m)^\s*\`$lnkPath = 'G:\\My Drive\.lnk'$", "        `$lnkPath = 'Z:\nonexistent.lnk'"
$block = $block -replace "(?m)^\s*\`$DriveLogDir = Join-Path.*$", "        `$DriveLogDir = '$drive'"

$WatchdogLog = Join-Path $scratch 'watchdog-test.log'
$timestamp   = '2026-07-19 14:00:00'
Invoke-Expression $block

""
"PART 2 - watchdog sync"
Get-ChildItem $drive -File | ForEach-Object { "  published: $($_.Name)  ($($_.Length) bytes)" }
"  csv content identical : $((Get-FileHash $csv).Hash -eq (Get-FileHash (Join-Path $drive $expected)).Hash)"
"  error log renamed     : $(Test-Path (Join-Path $drive "collector-error_$env:COMPUTERNAME.log"))"
"  no .tmp left behind   : $((Get-ChildItem $drive -Filter '*.tmp').Count -eq 0)"

# ---------- Part 3: idempotence ----------
$before = (Get-Item (Join-Path $drive $expected)).LastWriteTimeUtc
Start-Sleep -Milliseconds 1200
Invoke-Expression $block
$after = (Get-Item (Join-Path $drive $expected)).LastWriteTimeUtc
""
"PART 3 - second run with no local change"
"  destination untouched : $($before -eq $after)  (skip-unchanged working)"

# ---------- Part 4: append then resync ----------
Write-Entry -Timestamp ([datetime]'2026-07-19 14:01:00') -Application 'Idle' -Title '(Idle - no title)' -Duration 30
Invoke-Expression $block
""
"PART 4 - new row then resync"
"  drive rows now        : $((Import-Csv (Join-Path $drive $expected)).Count)  (expect 3)"
"  still identical       : $((Get-FileHash $csv).Hash -eq (Get-FileHash (Join-Path $drive $expected)).Hash)"

# ---------- Part 5: locked destination ----------
""
"PART 5 - destination locked mid-sync (the failure mode this ticket exists for)"
Write-Entry -Timestamp ([datetime]'2026-07-19 14:02:00') -Application 'excel' -Title 'Locked-window row' -Duration 40
"  local rows written    : $((Import-Csv $csv).Count)  (expect 4)"
$destFile = Join-Path $drive $expected
$fs = [System.IO.File]::Open($destFile, 'Open', 'ReadWrite', 'None')   # exclusive, like the sync daemon
try {
    Invoke-Expression $block
    "  sync deferred logged  : $((Get-Content $WatchdogLog | Select-String 'SYNC DEFERRED').Count -gt 0)"
    "  local row survived    : $((Import-Csv $csv).Count -eq 4)"
} finally { $fs.Close() }
Invoke-Expression $block
"  lands after unlock    : $((Import-Csv $destFile).Count -eq 4)"
"  no .tmp left behind   : $((Get-ChildItem $drive -Filter '*.tmp').Count -eq 0)"

# ---------- Part 6: shrink guard (bootstrap protection) ----------
""
"PART 6 - local file smaller than published (new-machine bootstrap)"
$driveRows = (Import-Csv $destFile).Count
# Simulate a collector starting against an empty local dir: fresh header-only file.
$Header = 'Timestamp,Date,Time,DayOfWeek,MachineName,ProcessName,WindowTitle,DurationSeconds'
Set-Content -Path $csv -Value $Header -Encoding UTF8
"  local reset to header only : $((Get-Item $csv).Length)b vs published $((Get-Item $destFile).Length)b"
Invoke-Expression $block
"  published file intact      : $((Import-Csv $destFile).Count -eq $driveRows)  (expect True - $driveRows rows)"
"  blocked and logged         : $((Get-Content $WatchdogLog | Select-String 'SYNC BLOCKED').Count -gt 0)"
"  no .tmp left behind        : $((Get-ChildItem $drive -Filter '*.tmp').Count -eq 0)"

# ---------- Part 7: recovery after correct seeding ----------
""
"PART 7 - seed local from published, then resume"
Copy-Item -LiteralPath $destFile -Destination $csv -Force
Write-Entry -Timestamp ([datetime]'2026-07-19 15:00:00') -Application 'brave' -Title 'Post-seed row' -Duration 10
Invoke-Expression $block
"  publishes again            : $((Import-Csv $destFile).Count -eq $driveRows + 1)  (expect True)"

""
"--- watchdog test log ---"
Get-Content $WatchdogLog
