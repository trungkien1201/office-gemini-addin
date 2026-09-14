Set WshShell = CreateObject("WScript.Shell")
WshShell.CurrentDirectory = "D:\office-gemini-addin"

' Tat moi tien trinh dang chiem cong 3000
WshShell.Run "cmd /c for /f ""tokens=5"" %a in ('netstat -aon ^| findstr /r "":3000.*LISTENING""') do taskkill /f /pid %a", 0, True

' Thong bao
WshShell.Run "powershell.exe -WindowStyle Hidden -Command ""Add-Type -AssemblyName System.Windows.Forms; `$icon = New-Object System.Windows.Forms.NotifyIcon; `$icon.Icon = [System.Drawing.SystemIcons]::Warning; `$icon.Visible = `$true; `$icon.ShowBalloonTip(2000, 'Gemini Office', 'Da tat server Gemini Office tren cong 3000.', [System.Windows.Forms.ToolTipIcon]::Warning); Start-Sleep -Seconds 3; `$icon.Dispose()""", 0, False
