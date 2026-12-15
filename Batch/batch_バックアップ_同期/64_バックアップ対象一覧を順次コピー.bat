@echo off
chcp 65001 >nul
setlocal
set /p "LIST=対象一覧ファイル（1行1フォルダー）: "
set /p "DST=バックアップ先ルート: "
for /f "usebackq delims=" %%D in ("%LIST%") do robocopy "%%D" "%DST%\%%~nxD" /E /COPY:DAT /R:2 /W:2
