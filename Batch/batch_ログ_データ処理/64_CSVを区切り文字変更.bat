@echo off
chcp 65001 >nul
setlocal
set /p "CSV=入力CSV: "
set /p "DELIMITER=新しい区切り文字（例: ;）: "
powershell -NoProfile -Command "Import-Csv -LiteralPath '%CSV%' | Export-Csv -LiteralPath '%USERPROFILE%\Desktop\changed.csv' -Delimiter '%DELIMITER%' -NoTypeInformation -Encoding UTF8"
