@echo off
chcp 65001 >nul
setlocal
set /p "SRC=同期元: "
set /p "DST=同期先: "
:again
robocopy "%SRC%" "%DST%" /E /COPY:DAT /R:2 /W:2
echo 再同期をもう一回実行しますか。
choice /C YN /M "再実行"
if errorlevel 2 exit /b 0
goto again
