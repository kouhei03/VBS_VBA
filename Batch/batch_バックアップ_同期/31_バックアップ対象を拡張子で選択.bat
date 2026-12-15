@echo off
chcp 65001 >nul
setlocal
set /p "SRC=バックアップ元: "
set /p "DST=バックアップ先: "
set /p "PATTERN=対象パターン（例: *.docx,*.xlsx）: "
set "ARG="
for %%P in (%PATTERN%) do set "ARG=%ARG% %%P"
robocopy "%SRC%" "%DST%" %ARG% /COPY:DAT /R:2 /W:2
