@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\backup_operations_guide.txt"
(echo バックアップ運用案内& echo.& echo 1. 元フォルダーと空き容量を確認& echo 2. 重要ファイルをロックしていないか確認& echo 3. 差分・ミラーの削除動作を確認& echo 4. 世代保持日数と件数を確認& echo 5. 復元テストを定期的に実施)>"%OUT%"
start "" notepad.exe "%OUT%"
