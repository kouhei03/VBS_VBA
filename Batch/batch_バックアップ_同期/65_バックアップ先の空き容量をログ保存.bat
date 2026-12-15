@echo off
chcp 65001 >nul
setlocal
set /p "DST=バックアップ先: "
set "LOG=%USERPROFILE%\Desktop\backup_capacity.log"
for /f "tokens=1-3" %%A in ('dir /-c "%DST%" ^| findstr /i "available"') do echo %date% %time% %%A %%B %%C>>"%LOG%"
