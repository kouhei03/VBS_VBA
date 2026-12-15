@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\cloud_regions.txt"
echo AWSリージョン >>"%OUT%"
aws ec2 describe-regions --query "Regions[].RegionName" --output text >>"%OUT%" 2>&1
echo Azureリージョン >>"%OUT%"
az account list-locations --query "[].name" -o tsv >>"%OUT%" 2>&1
echo GCPリージョン >>"%OUT%"
gcloud compute regions list --format="value(name)" >>"%OUT%" 2>&1
echo 一覧を保存しました: %OUT%
start "" notepad.exe "%OUT%"
