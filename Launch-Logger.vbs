Set sh = CreateObject("WScript.Shell")
WScript.Sleep 30000
sh.Run "powershell.exe -ExecutionPolicy Bypass -NonInteractive -File ""C:\GMFC\scripts\Collect-WindowActivity.ps1""", 0, False