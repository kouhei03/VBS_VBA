@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\system_maintenance_guide.txt"
(echo Windowsシステムメンテナンス案内& echo.& echo 1. まずディスクとサービスの状態を確認& echo 2. 管理者権限で変更処理を実行& echo 3. 再起動が必要な処理は作業を保存後に実行& echo 4. ドライバー、イベントログ、サービス設定は復旧手順も確認)>"%OUT%"
echo メンテナンス案内を作成しました: %OUT%
start "" notepad.exe "%OUT%"
