@echo off
chcp 65001 >nul
setlocal
set /p "SRC=バックアップ元: "
set /p "DST=バックアップ先: "
set /p "EXCLUDE=除外パターン（例: *.tmp,node_modules）: "
set "ARG="
for %%P in (%EXCLUDE%) do set "ARG=%ARG% /XF %%P"
robocopy "%SRC%" "%DST%" /E /COPY:DAT /R:2 /W:2 %ARG%
