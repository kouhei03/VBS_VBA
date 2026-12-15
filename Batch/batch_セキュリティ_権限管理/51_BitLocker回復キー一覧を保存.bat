@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set "OUT=%USERPROFILE%\Desktop\bitlocker_recovery_keys.txt"
manage-bde -protectors -get C: >"%OUT%" 2>&1
echo 回復キー情報を保存しました。情報漏えいに注意してください: %OUT%
pause
