@echo off
chcp 65001 >nul
setlocal
set /p "IMAGE=イメージ名またはID: "
docker run --rm -it "%IMAGE%"
