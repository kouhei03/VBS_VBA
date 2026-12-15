@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\development_environment.txt"
echo 開発環境診断 >"%OUT%"
git --version >>"%OUT%" 2>&1
node --version >>"%OUT%" 2>&1
python --version >>"%OUT%" 2>&1
dotnet --version >>"%OUT%" 2>&1
docker version >>"%OUT%" 2>&1
kubectl version --client >>"%OUT%" 2>&1
start "" notepad.exe "%OUT%"
