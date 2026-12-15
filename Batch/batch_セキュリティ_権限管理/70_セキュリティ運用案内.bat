@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\security_operations_guide.txt"
(echo セキュリティ運用案内& echo.& echo 1. 特権変更は事前承認を確認& echo 2. ACL・所有者変更は対象と継承範囲を確認& echo 3. パスワード・回復キー・トークンをログへ保存しない& echo 4. 侵害疑い時は証拠保全後に隔離& echo 5. Defender・ファイアウォールの無効化は承認不要で行わない)>"%OUT%"
echo セキュリティ運用案内を作成しました: %OUT%
start "" notepad.exe "%OUT%"
