@echo off
chcp 65001 >nul
setlocal
echo 1: 差分バックアップ
echo 2: ミラーリング
echo 3: 世代フォルダー作成
set /p "ACTION=操作を選択 (1-3): "
set /p "SRC=同期元: "
set /p "DST=同期先: "
if "%ACTION%"=="1" robocopy "%SRC%" "%DST%" /E /COPY:DAT /R:2 /W:2
if "%ACTION%"=="2" robocopy "%SRC%" "%DST%" /MIR /COPY:DAT /R:2 /W:2
if "%ACTION%"=="3" for /f "delims=" %%D in ('powershell -NoProfile -Command "(Get-Date).ToString('yyyyMMdd_HHmmss')"') do robocopy "%SRC%" "%DST%\%%D" /E /COPY:DAT /R:2 /W:2
