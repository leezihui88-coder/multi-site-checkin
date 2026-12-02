# 報到系統 VM 一鍵安裝（Windows VM，請用「系統管理員」身分執行 PowerShell）
#   powershell -ExecutionPolicy Bypass -File install_vm.ps1
# 做的事：
#   1. 安裝 Python 套件（streamlit / openpyxl / pandas）
#   2. Windows 防火牆開放 8501 port（讓 4 區電腦連得進來）
#   3. 建立排程工作：VM 開機就自動啟動報到網頁，不用登入、不用開視窗
#   4. 立即啟動並顯示 4 區的連線網址
$ErrorActionPreference = "Stop"
$Dir  = $PSScriptRoot
$Port = 8501
$Task = "CheckinStreamlit"

# 1. 找 Python 並安裝套件
$Py = (Get-Command python -ErrorAction SilentlyContinue).Source
if (-not $Py) { throw "找不到 python，請先安裝 Python 3.12（安裝時勾選 Add to PATH / Install for all users）" }
Write-Host "Python: $Py"
& $Py -m pip install -r "$Dir\requirements.txt"

# 2. 防火牆
if (-not (Get-NetFirewallRule -DisplayName "$Task $Port" -ErrorAction SilentlyContinue)) {
    New-NetFirewallRule -DisplayName "$Task $Port" -Direction Inbound -Protocol TCP -LocalPort $Port -Action Allow | Out-Null
}
Write-Host "防火牆已開放 TCP $Port"

# 3. 開機自動啟動（以 SYSTEM 身分在背景執行，掛掉 1 分鐘後自動重試）
$action    = New-ScheduledTaskAction -Execute $Py -WorkingDirectory $Dir `
             -Argument "-m streamlit run checkin_web.py --server.address 0.0.0.0 --server.port $Port --server.headless true"
$trigger   = New-ScheduledTaskTrigger -AtStartup
$principal = New-ScheduledTaskPrincipal -UserId "SYSTEM" -LogonType ServiceAccount -RunLevel Highest
$settings  = New-ScheduledTaskSettingsSet -ExecutionTimeLimit (New-TimeSpan -Seconds 0) `
             -RestartCount 999 -RestartInterval (New-TimeSpan -Minutes 1) -AllowStartIfOnBatteries
Register-ScheduledTask -TaskName $Task -Action $action -Trigger $trigger -Principal $principal -Settings $settings -Force | Out-Null

# 4. 重新啟動服務並檢查
Stop-ScheduledTask -TaskName $Task -ErrorAction SilentlyContinue
Start-ScheduledTask -TaskName $Task
$ok = $false
foreach ($i in 1..15) {
    Start-Sleep -Seconds 2
    try { if ((Invoke-WebRequest "http://localhost:$Port/_stcore/health" -UseBasicParsing).StatusCode -eq 200) { $ok = $true; break } } catch {}
}
if (-not $ok) { throw "啟動逾時，請檢查 config.ini 與員工名單路徑，或手動執行 啟動網頁版.bat 看錯誤訊息" }

# 顯示各區網址（從 config.ini 讀區域清單）
$ip    = (Get-NetIPAddress -AddressFamily IPv4 | Where-Object { $_.IPAddress -notlike "127.*" -and $_.IPAddress -notlike "169.254.*" } | Select-Object -First 1).IPAddress
$line  = (Get-Content "$Dir\config.ini" -Encoding UTF8 | Where-Object { $_ -match "^\s*報到區域\s*=" })
$sites = ($line -split "=", 2)[1].Split(",") | ForEach-Object { $_.Trim() } | Where-Object { $_ }
Write-Host "`n安裝完成，各區用瀏覽器開以下網址（建議加入書籤）：" -ForegroundColor Green
foreach ($s in $sites) { Write-Host ("  {0,-8} http://{1}:{2}/?site={3}" -f $s, $ip, $Port, [uri]::EscapeDataString($s)) }
Write-Host "`n停止服務：Stop-ScheduledTask $Task　　移除：Unregister-ScheduledTask $Task"
