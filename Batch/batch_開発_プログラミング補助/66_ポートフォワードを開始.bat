@echo off
chcp 65001 >nul
setlocal
set /p "SERVICE=Service名（例: deployment/api）: "
set /p "PORT=ローカルポート:リモートポート（例: 8080:80）: "
set /p "NAMESPACE=ネームスペース: "
kubectl port-forward -n "%NAMESPACE%" "%SERVICE%" "%PORT%"
