@echo off
chcp 65001 >nul
setlocal
set /p "SRC=比較元フォルダー: "
set /p "DST=比較先フォルダー: "
powershell -NoProfile -Command "$src='%SRC%'; $dst='%DST%'; Get-ChildItem -LiteralPath $src -Recurse -File | ForEach-Object {$r=$_.FullName.Substring($src.Length).TrimStart('\'); $d=Join-Path $dst $r; $state=if(Test-Path $d){if((Get-FileHash $_.FullName -Algorithm SHA256).Hash -eq (Get-FileHash $d -Algorithm SHA256).Hash){'一致'}else{'差異'}}else{'比較先なし'}; [pscustomobject]@{File=$r;State=$state} } | Format-Table -AutoSize"
