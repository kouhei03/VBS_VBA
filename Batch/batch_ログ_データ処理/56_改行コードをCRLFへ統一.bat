@echo off
chcp 65001 >nul
setlocal
set /p "FILE=入力テキスト: "
powershell -NoProfile -Command "$text=[IO.File]::ReadAllText('%FILE%').Replace(\"`r`n\",\"`n\").Replace(\"`r\",\"`n\").Replace(\"`n\",\"`r`n\"); [IO.File]::WriteAllText('%USERPROFILE%\Desktop\crlf_output.txt',$text,[Text.UTF8Encoding]::new($false))"
