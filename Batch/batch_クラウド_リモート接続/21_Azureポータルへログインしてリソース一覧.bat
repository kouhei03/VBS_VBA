@echo off
chcp 65001 >nul
setlocal
where az >nul 2>&1
if errorlevel 1 echo Azure CLIが必要です。 & exit /b 1
az login
if errorlevel 1 exit /b 1
set /p "SUB=対象サブスクリプションID（空欄可）: "
if not "%SUB%"=="" az account set --subscription "%SUB%"
az resource list --output table
pause
