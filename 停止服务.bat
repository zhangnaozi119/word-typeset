@echo off
echo 正在停止 自动排版服务（端口 8080）...
powershell -NoProfile -Command "$p=Get-NetTCPConnection -LocalPort 8080 -State Listen -ErrorAction SilentlyContinue; if($p){$p|ForEach-Object{Stop-Process -Id $_.OwningProcess -Force}; Write-Host '[OK] 已停止服务'} else {Write-Host '[INFO] 未检测到运行中的服务'}"
pause