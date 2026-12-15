@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\disk_usage.txt"
wmic logicaldisk get Caption,VolumeName,FileSystem,Size,Freespace /format:table >"%OUT%"
echo ディスク容量一覧を保存しました: %OUT%
start "" notepad.exe "%OUT%"
