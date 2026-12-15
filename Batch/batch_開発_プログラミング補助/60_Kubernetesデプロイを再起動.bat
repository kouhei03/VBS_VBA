@echo off
chcp 65001 >nul
setlocal
set /p "NAMESPACE=ネームスペース: "
set /p "DEPLOY=Deployment名: "
kubectl rollout restart deployment/"%DEPLOY%" -n "%NAMESPACE%"
