@echo off
chcp 65001 >nul
setlocal
set /p "DST=バックアップ先: "
for %%D in ("%DST%") do (
  wmic logicaldisk where "Caption='%%~dD'" get Caption,VolumeName,Size,FreeSpace
)
