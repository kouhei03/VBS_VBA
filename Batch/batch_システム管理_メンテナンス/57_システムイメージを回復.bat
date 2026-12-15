@echo off
chcp 65001 >nul
setlocal
echo システムイメージ回復は回復環境またはWindowsインストーラーから実行してください。
control /name Microsoft.Recovery
