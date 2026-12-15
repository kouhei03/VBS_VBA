@echo off
chcp 65001 >nul
setlocal
set /p "DST=バックアップフォルダー: "
if exist "%DST%\*" start "" "%DST%" else echo フォルダーが見つかりません。
