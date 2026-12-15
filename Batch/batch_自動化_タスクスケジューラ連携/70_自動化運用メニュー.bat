@echo off
chcp 65001 >nul
setlocal
echo 1: タスク一覧
echo 2: タスク実行
echo 3: 設定診断
set /p "ACTION=操作を選択 (1-3): "
if "%ACTION%"=="1" schtasks /Query /FO TABLE
if "%ACTION%"=="2" (
  set /p "TASK=タスク名: "
  schtasks /Run /TN "%TASK%"
)
if "%ACTION%"=="3" schtasks /Query /FO LIST /V
