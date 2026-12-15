@echo off
chcp 65001 >nul
setlocal
set /p "HOST=ホスト名またはIP: "
set /p "PORT=gRPCポート: "
if "%HOST%"=="" exit /b 1
powershell -NoProfile -Command "$tcp=New-Object Net.Sockets.TcpClient; $task=$tcp.ConnectAsync('%HOST%',%PORT%); if($task.Wait(10000)){'接続成功'}else{'接続失敗またはタイムアウト'}; $tcp.Dispose()"
pause
