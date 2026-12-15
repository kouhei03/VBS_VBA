@echo off
chcp 65001 >nul
setlocal
set /p "CONTEXT=kubectlコンテキスト名: "
kubectl config use-context "%CONTEXT%"
