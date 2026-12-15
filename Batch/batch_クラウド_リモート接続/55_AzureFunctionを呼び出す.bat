@echo off
chcp 65001 >nul
setlocal
set /p "URL=FunctionのHTTPS URL: "
set /p "METHOD=HTTPメソッド（GET/POST）: "
if "%METHOD%"=="" set "METHOD=GET"
if "%METHOD%"=="POST" (
  set /p "BODY=JSON本文: "
  curl -X POST -H "Content-Type: application/json" -d "%BODY%" "%URL%"
) else (
  curl -X GET "%URL%"
)
pause
