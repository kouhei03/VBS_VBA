@echo off
chcp 65001 >nul
setlocal
where aws >nul 2>&1
if errorlevel 1 echo AWS CLIが必要です。 & exit /b 1
set /p "PROFILE=使用するAWSプロファイル（空欄可）: "
set /p "REGION=リージョン（例: ap-northeast-1）: "
if "%REGION%"=="" exit /b 1
if "%PROFILE%"=="" (
  set "AWS_REGION=%REGION%"
  aws sts get-caller-identity
) else (
  set "AWS_PROFILE=%PROFILE%"
  set "AWS_REGION=%REGION%"
  aws sts get-caller-identity --profile "%PROFILE%"
)
pause
