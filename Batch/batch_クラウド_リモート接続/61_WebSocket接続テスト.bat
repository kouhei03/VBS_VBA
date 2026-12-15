@echo off
chcp 65001 >nul
setlocal
set /p "URL=WebSocket URL（ws:// または wss://）: "
if "%URL%"=="" exit /b 1
powershell -NoProfile -Command "$ws=[System.Net.WebSockets.ClientWebSocket]::new(); $task=$ws.ConnectAsync([Uri]'%URL%',[Threading.CancellationToken]::None); $task.Wait(10000); if($task.IsCompletedSuccessfully){Write-Host '接続成功: '+$ws.State; $ws.Dispose()}else{Write-Host '接続失敗またはタイムアウト'}"
pause
