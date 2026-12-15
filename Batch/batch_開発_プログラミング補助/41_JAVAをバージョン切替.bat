@echo off
chcp 65001 >nul
setlocal
set /p "JAVA_HOME=対象JDKのJAVA_HOMEパス: "
if not exist "%JAVA_HOME%\bin\java.exe" echo JDKが見つかりません。 & exit /b 1
setx JAVA_HOME "%JAVA_HOME%"
set "PATH=%JAVA_HOME%\bin;%PATH%"
java -version
