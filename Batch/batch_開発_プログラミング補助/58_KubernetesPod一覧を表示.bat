@echo off
chcp 65001 >nul
setlocal
set /p "NAMESPACE=ネームスペース（空欄可）: "
if "%NAMESPACE%"=="" kubectl get pods -A else kubectl get pods -n "%NAMESPACE%"
