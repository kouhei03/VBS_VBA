@echo off
chcp 65001 >nul
setlocal
set /p "SRC=同期元: "
set /p "DST=同期先: "
echo 元: %SRC%
echo 先: %DST%
set "CONFIRM="
set /p "CONFIRM=実行する場合は YES と入力: "
if /i not "%CONFIRM%"=="YES" exit /b 0
robocopy "%SRC%" "%DST%" /E /COPY:DAT /R:2 /W:2
