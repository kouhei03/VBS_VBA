@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
set /p "VID_PID=USB VID/PID（例: VID_046D^&PID_C52B）: "
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
powershell -NoProfile -Command "$target='%VID_PID%'; while($true){$usb=Get-PnpDevice -PresentOnly -ErrorAction SilentlyContinue | Where-Object {$_.InstanceId -like ('*'+$target+'*')}; if($usb){Start-Process -FilePath '%APP%'; break}; Start-Sleep -Seconds 5}"
pause
