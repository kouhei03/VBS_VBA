@echo off
chcp 65001 >nul
setlocal
set /p "NAMESPACE=ネームスペース: "
set /p "POD=Pod名: "
kubectl logs -n "%NAMESPACE%" "%POD%" >"%USERPROFILE%\Desktop\pod_log.txt"
