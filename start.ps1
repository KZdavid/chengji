$python = "C:\ProgramData\miniconda3\envs\py313\python.exe"

$port = 8000
while ($port -le 8010) {
    $inUse = netstat -ano 2>$null | Select-String ":$port " | Select-String "LISTENING"
    if (-not $inUse) { break }
    Write-Host "[WARN] 端口 $port 已被占用" -ForegroundColor Yellow
    $port++
}

if ($port -gt 8010) {
    Write-Host "错误: 端口 8000-8010 全部被占用" -ForegroundColor Red
    Pause
    exit 1
}

Write-Host "成绩录入系统 - 端口 $port" -ForegroundColor Green
Write-Host "浏览器即将打开..."

Start-Process "http://localhost:$port"
$env:PORT = $port
& $python app.py
