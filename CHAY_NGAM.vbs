Set WshShell = CreateObject("WScript.Shell")
WshShell.CurrentDirectory = "D:\office-gemini-addin"

' 1. Tu dong dong tien trinh cu tren cong 3000
WshShell.Run "cmd /c for /f ""tokens=5"" %a in ('netstat -aon ^| findstr /r "":3000.*LISTENING""') do taskkill /f /pid %a", 0, True

' 2. Khoi dong server an hoan toan duoi nen (khong hien cua so den, chay doc lap vinh vien)
WshShell.Run "powershell.exe -WindowStyle Hidden -Command ""Start-Process node -ArgumentList 'server.js' -WorkingDirectory 'D:\office-gemini-addin' -WindowStyle Hidden""", 0, True

' 3. Thong bao nhe cho nguoi dung
WshShell.Run "powershell.exe -WindowStyle Hidden -Command ""Add-Type -AssemblyName System.Windows.Forms; `$icon = New-Object System.Windows.Forms.NotifyIcon; `$icon.Icon = [System.Drawing.SystemIcons]::Information; `$icon.Visible = `$true; `$icon.ShowBalloonTip(2000, 'Gemini Office', 'Server da duoc bat chay ngam thanh cong (Port 3000).', [System.Windows.Forms.ToolTipIcon]::Info); Start-Sleep -Seconds 3; `$icon.Dispose()""", 0, False
