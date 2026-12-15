@echo off
chcp 65001 >nul
setlocal
set /p "ROOT=ルートフォルダー: "
set /p "NAMES=フォルダー名をカンマ区切りで入力: "
for %%N in (%NAMES%) do mkdir "%ROOT%\%%N" 2>nul
