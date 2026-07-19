try {
    # --- Constants ---
    $HeartbeatFile   = 'C:\GMFC\state\collector-heartbeat.txt'
    $CollectorScript = 'C:\GMFC\scripts\Collect-WindowActivity.ps1'
    $WatchdogLog     = 'C:\GMFC\state\watchdog.log'
    $StaleThresholdS = 120

    $now = [DateTime]::UtcNow
    $timestamp = $now.ToString('yyyy-MM-dd HH:mm:ss')

    # --- 1. Read heartbeat file ---
    $stale = $false
    $reason = ''

    if (-not (Test-Path $HeartbeatFile)) {
        $stale = $true
        $reason = 'file missing'
    } else {
        $raw = (Get-Content $HeartbeatFile -Raw).Trim()
        $heartbeatTime = [DateTime]::Parse($raw, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AssumeUniversal -bor [System.Globalization.DateTimeStyles]::AdjustToUniversal)
        $ageS = [int]($now - $heartbeatTime).TotalSeconds
        if ($ageS -gt $StaleThresholdS) {
            $stale = $true
            $reason = "age: ${ageS}s"
        }
    }

    # --- 2. Stale - restart collector ---
    if ($stale) {
        $logEntry = "[$timestamp] STALE - restarting collector ($reason)"
        Add-Content -Path $WatchdogLog -Value $logEntry -Encoding UTF8

        # Kill existing collector processes
        Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object {
            $_.CommandLine -match 'Collect-WindowActivity\.ps1'
        } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }

        # Launch collector
        Start-Process powershell.exe -ArgumentList @(
            '-ExecutionPolicy', 'Bypass',
            '-WindowStyle', 'Hidden',
            '-NonInteractive',
            '-File', $CollectorScript
        )

        # Toast notification (best-effort)
        try {
            [Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime] | Out-Null
            $template = [Windows.UI.Notifications.ToastNotificationManager]::GetTemplateContent([Windows.UI.Notifications.ToastTemplateType]::ToastText02)
            $textNodes = $template.GetElementsByTagName('text')
            $textNodes.Item(0).AppendChild($template.CreateTextNode('GMFC Logger')) | Out-Null
            $textNodes.Item(1).AppendChild($template.CreateTextNode("Collector restarted - was stale ($reason)")) | Out-Null
            $appId = '{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\WindowsPowerShell\v1.0\powershell.exe'
            $notifier = [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($appId)
            $toast = [Windows.UI.Notifications.ToastNotification]::new($template)
            $notifier.Show($toast)
        } catch { }
    }
    # --- 3. Healthy ---
    else {
        $logEntry = "[$timestamp] OK - heartbeat age ${ageS}s"
        Add-Content -Path $WatchdogLog -Value $logEntry -Encoding UTF8
    }

    # --- 4. Log rotation ---
    if ((Test-Path $WatchdogLog) -and (Get-Item $WatchdogLog).Length -gt 512000) {
        $lines = Get-Content $WatchdogLog -Tail 1000
        $lines | Set-Content $WatchdogLog -Encoding UTF8
    }

    # --- 5. Publish local logs to Drive (GMFC-36) ---
    # The collector now appends to C:\GMFC\logs\ so that Drive's sync daemon can never
    # take a handle on its append target. Getting the data into Drive is this step's job.
    #
    # Wrapped in its own try/catch on purpose: keeping the collector alive is this
    # script's primary duty, and a sync problem must never be able to disturb it.
    # Deliberately last for the same reason.
    #
    # Whole-file overwrite is safe because GMFC-34 guarantees exactly one writer per
    # filename, so there is never a merge to get wrong. A failed copy is not data loss --
    # the local file remains authoritative and the next cycle retries against it.
    try {
        $LocalLogDir = 'C:\GMFC\logs'

        $shell = New-Object -ComObject WScript.Shell
        $lnkPath = 'G:\My Drive.lnk'
        if (Test-Path $lnkPath) {
            $DriveRoot = $shell.CreateShortcut($lnkPath).TargetPath
        } else {
            $DriveRoot = 'G:\My Drive'
        }
        $DriveLogDir = Join-Path $DriveRoot 'AgentWorkspace\time_audit\logs'

        if ((Test-Path $LocalLogDir) -and (Test-Path $DriveLogDir)) {
            foreach ($file in Get-ChildItem -Path $LocalLogDir -File) {

                # The error log needs a machine suffix the CSVs already carry, or the two
                # machines land it under one name and re-create the GMFC-34 fork here.
                if ($file.Name -eq 'collector-error.log') {
                    $destName = "collector-error_$env:COMPUTERNAME.log"
                } else {
                    $destName = $file.Name
                }
                $dest = Join-Path $DriveLogDir $destName

                # Refuse to shrink a published file. These logs are append-only, so a local
                # file smaller than what is already on Drive never means "publish this" --
                # it means the local side is incomplete, and copying would destroy rows.
                #
                # The case this exists for is bootstrapping a machine: a collector starting
                # against an empty C:\GMFC\logs\ creates a fresh one-row file, and without
                # this guard the next sync would overwrite that machine's existing Drive
                # history with it. Seeding the local file first is the correct procedure,
                # but procedure is not a safeguard.
                if (Test-Path $dest) {
                    $d = Get-Item $dest
                    if ($file.Length -lt $d.Length) {
                        Add-Content -Path $WatchdogLog -Encoding UTF8 `
                            -Value "[$timestamp] SYNC BLOCKED $($file.Name): local $($file.Length)b < published $($d.Length)b - refusing to overwrite"
                        continue
                    }
                    # Skip files already published unchanged, so a closed-out month is not
                    # re-uploaded every 15 minutes for the rest of time.
                    if ($d.Length -eq $file.Length -and $d.LastWriteTimeUtc -ge $file.LastWriteTimeUtc) {
                        continue
                    }
                }

                # Stage then move, so a reader on the Drive side never observes a
                # half-written file. The collector may be appending mid-copy; a torn
                # trailing line is possible in the staged copy but is corrected by the
                # next cycle, and never touches the authoritative local file.
                $tmp = "$dest.tmp"
                try {
                    Copy-Item -LiteralPath $file.FullName -Destination $tmp -Force -ErrorAction Stop
                    Move-Item -LiteralPath $tmp -Destination $dest -Force -ErrorAction Stop
                } catch {
                    Add-Content -Path $WatchdogLog -Encoding UTF8 `
                        -Value "[$timestamp] SYNC DEFERRED $($file.Name): $($_.Exception.Message)"
                    if (Test-Path $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
                }
            }
        }
        else {
            Add-Content -Path $WatchdogLog -Encoding UTF8 `
                -Value "[$timestamp] SYNC SKIPPED - path unavailable (local=$(Test-Path $LocalLogDir) drive=$(Test-Path $DriveLogDir))"
        }
    }
    catch {
        Add-Content -Path $WatchdogLog -Encoding UTF8 `
            -Value "[$timestamp] SYNC ERROR - $($_.Exception.Message)"
    }
}
catch {
    $ts = [DateTime]::UtcNow.ToString('yyyy-MM-dd HH:mm:ss')
    $msg = "[$ts] [ERROR] $($_.Exception.Message)"
    Add-Content -Path 'C:\GMFC\state\watchdog.log' -Value $msg -Encoding UTF8
}

