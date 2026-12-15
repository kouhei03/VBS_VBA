@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\network_communication_guide.txt"
(echo ネットワーク通信案内& echo.& echo 1. IP設定とゲートウェイを確認& echo 2. DNS解決と経路を確認& echo 3. 必要なポートの疎通を確認& echo 4. ファイアウォールとセキュリティポリシーを確認& echo 5. 設定変更後はネットワークスタックまたは再起動を検討)>"%OUT%"
echo 通信案内を作成しました: %OUT%
start "" notepad.exe "%OUT%"
