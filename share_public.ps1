param(
    [int]$Port = 5000
)

$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path

$listener = Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction SilentlyContinue
if (-not $listener) {
    Start-Process -FilePath python -ArgumentList "app.py" -WorkingDirectory $projectRoot -WindowStyle Hidden
    Start-Sleep -Seconds 3
}

Write-Host "Локальный сервер должен быть доступен на http://127.0.0.1:$Port"
Write-Host "Запускаю публичный SSH-туннель через localhost.run"
Write-Host "Оставьте это окно открытым, пока сайт нужен другим людям."

ssh -o StrictHostKeyChecking=no -o ServerAliveInterval=30 -R 80:127.0.0.1:$Port nokey@localhost.run
