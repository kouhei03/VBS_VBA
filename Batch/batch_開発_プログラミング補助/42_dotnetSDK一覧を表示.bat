@echo off
chcp 65001 >nul
setlocal
dotnet --list-sdks
dotnet --list-runtimes
