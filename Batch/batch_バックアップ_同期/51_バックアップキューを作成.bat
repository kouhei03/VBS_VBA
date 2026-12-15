@echo off
chcp 65001 >nul
setlocal
set "QUEUE=%USERPROFILE%\Desktop\backup_queue.txt"
set /p "ITEM=バックアップ元またはコマンド: "
echo %ITEM%>>"%QUEUE%"
echo キューへ追加しました: %QUEUE%
