Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$workDir = "C:\Users\Admin\.gemini\antigravity-ide\scratch\office-gemini-addin"
Set-Location $workDir

# Start node server if not running
$existingNode = Get-Process node -ErrorAction SilentlyContinue | Where-Object {
    try {
        (Get-CimInstance Win32_Process -Filter "ProcessId = $($_.Id)").CommandLine -like "*server.js*"
    } catch { $false }
}

if (-not $existingNode) {
    Start-Process -FilePath "node.exe" -ArgumentList "server.js" -WorkingDirectory $workDir -WindowStyle Hidden
}

$iconPath = Join-Path $workDir "assets\gemini.ico"

$notifyIcon = New-Object System.Windows.Forms.NotifyIcon
if (Test-Path $iconPath) {
    $notifyIcon.Icon = New-Object System.Drawing.Icon($iconPath)
} else {
    $notifyIcon.Icon = [System.Drawing.SystemIcons]::Application
}

$notifyIcon.Text = "Gemini Office Suite (Port 3000)"
$notifyIcon.Visible = $true

# Context Menu
$contextMenu = New-Object System.Windows.Forms.ContextMenuStrip

$menuTitle = $contextMenu.Items.Add("✦ Gemini Office Suite")
$menuTitle.Enabled = $false
$menuTitle.Font = New-Object System.Drawing.Font($contextMenu.Font, [System.Drawing.FontStyle]::Bold)

$contextMenu.Items.Add("-") | Out-Null

$menuOpen = $contextMenu.Items.Add("🌐 Mở Giao Diện Web")
$menuOpen.add_Click({
    Start-Process "https://localhost:3000/taskpane.html"
})

$menuFolder = $contextMenu.Items.Add("📁 Mở Thư Mục Mã Nguồn")
$menuFolder.add_Click({
    Start-Process "explorer.exe" $workDir
})

$menuRestart = $contextMenu.Items.Add("🔄 Khởi Động Lại Server")
$menuRestart.add_Click({
    Get-Process node -ErrorAction SilentlyContinue | ForEach-Object {
        try {
            $cmd = (Get-CimInstance Win32_Process -Filter "ProcessId = $($_.Id)").CommandLine
            if ($cmd -like "*server.js*") { Stop-Process -Id $_.Id -Force }
        } catch {}
    }
    Start-Process -FilePath "node.exe" -ArgumentList "server.js" -WorkingDirectory $workDir -WindowStyle Hidden
    $notifyIcon.ShowBalloonTip(2000, "Gemini Office", "Đã khởi động lại server trên cổng 3000.", [System.Windows.Forms.ToolTipIcon]::Info)
})

$contextMenu.Items.Add("-") | Out-Null

$menuExit = $contextMenu.Items.Add("❌ Tắt / Thoát")
$menuExit.add_Click({
    $notifyIcon.Visible = $false
    $notifyIcon.Dispose()
    [System.Windows.Forms.Application]::Exit()
})

$notifyIcon.ContextMenuStrip = $contextMenu

# Double click opens web preview
$notifyIcon.add_DoubleClick({
    Start-Process "https://localhost:3000/taskpane.html"
})

$notifyIcon.ShowBalloonTip(1500, "Gemini Office Suite", "Đang chạy ngầm cùng 9Router trên khay hệ thống.", [System.Windows.Forms.ToolTipIcon]::Info)

# Run message loop
[System.Windows.Forms.Application]::Run()
