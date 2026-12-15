@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\backup_targets.txt"
set /p "DIR=バックアップ対象フォルダー: "
echo %DIR%>>"%OUT%"
echo 対象を記録しました: %OUT%
