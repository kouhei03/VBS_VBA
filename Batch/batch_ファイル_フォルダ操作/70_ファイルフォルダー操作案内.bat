@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\file_folder_operations_guide.txt"
(echo ファイル・フォルダー操作案内& echo.& echo 1. 対象パスを確認& echo 2. 削除・移動前にプレビュー& echo 3. ネットワークパスは接続を確認& echo 4. 属性解除や階層削除は権限と影響範囲に注意& echo 5. 自動振分前にバックアップ)>"%OUT%"
start "" notepad.exe "%OUT%"
