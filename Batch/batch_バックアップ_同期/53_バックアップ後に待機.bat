@echo off
chcp 65001 >nul
setlocal
set /p "SRC=同期元: "
set /p "DST=同期先: "
set /p "SECONDS=完了後の待機秒数: "
robocopy "%SRC%" "%DST%" /E /COPY:DAT /R:2 /W:2
timeout /t %SECONDS% /nobreak
