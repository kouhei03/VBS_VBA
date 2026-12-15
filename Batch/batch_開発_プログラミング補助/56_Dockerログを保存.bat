@echo off
chcp 65001 >nul
setlocal
set /p "CONTAINER=コンテナー名またはID: "
set "OUT=%USERPROFILE%\Desktop\docker_log.txt"
docker logs --timestamps "%CONTAINER%" >"%OUT%" 2>&1
