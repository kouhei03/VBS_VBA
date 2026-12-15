@echo off
chcp 65001 >nul
setlocal
set /p "XML=タスク定義XMLのパス: "
set /p "TASK=登録するタスク名: "
if not exist "%XML%" echo XMLが見つかりません。 & exit /b 1
schtasks /Create /TN "%TASK%" /XML "%XML%"
