@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\cloud_remote_access_guide.txt"
(echo クラウド・リモート接続案内& echo.& echo 1. クラウドCLIへログイン& echo    aws sts get-caller-identity& echo    az account show& echo    gcloud auth list& echo.& echo 2. SSH接続& echo    ssh -p 22 user@host& echo.& echo 3. VPNまたは踏み台経由& echo    必要なポートとルートを確認& echo.& echo 4. 秘密情報& echo    鍵・トークン・パスワードをBATファイルやログへ保存しないでください。)>"%OUT%"
echo 接続案内を作成しました: %OUT%
start "" notepad.exe "%OUT%"
