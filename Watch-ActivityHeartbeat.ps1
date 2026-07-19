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
}
catch {
    $ts = [DateTime]::UtcNow.ToString('yyyy-MM-dd HH:mm:ss')
    $msg = "[$ts] [ERROR] $($_.Exception.Message)"
    Add-Content -Path 'C:\GMFC\state\watchdog.log' -Value $msg -Encoding UTF8
}

