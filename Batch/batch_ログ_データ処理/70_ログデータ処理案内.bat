@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\log_data_processing_guide.txt"
(echo ログ・データ処理案内& echo.& echo 1. 元データのバックアップを確認& echo 2. 文字コードと改行コードを確認& echo 3. CSV列名と区切り文字を確認& echo 4. JSON XMLの検証を実施& echo 5. 出力先と個人情報取り扱いを確認)>"%OUT%"
start "" notepad.exe "%OUT%"
