@echo off
chcp 65001 >nul
setlocal
set /p "SRC=同期元: "
set /p "DST=同期先: "
set /p "ADDRESS=通知先メールアドレス: "
robocopy "%SRC%" "%DST%" /E /COPY:DAT /R:2 /W:2
powershell -NoProfile -Command "Start-Process ('mailto:'+('%ADDRESS%' -replace ' ','%20')+'?subject=バックアップ完了&body=バックアップ処理が完了しました。')"
