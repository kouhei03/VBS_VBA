@echo off
chcp 65001 >nul
setlocal
set /p "URL=WebSocket URL（ws://またはwss://）: "
if "%URL%"=="" exit /b 1
powershell -NoProfile -Command "$ws=[System.Net.WebSockets.ClientWebSocket]::new(); $task=$ws.ConnectAsync([Uri]'%URL%',[Threading.CancellationToken]::None); $task.Wait(10000); if($task.IsCompletedSuccessfully){Write-Host '接続成功'}else{Write-Host '接続失敗またはタイムアウト'}; $ws.Dispose()"
pause
