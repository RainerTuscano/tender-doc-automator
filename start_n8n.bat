@echo off
cd /d "%~dp0"
set LOGFILE="n8n_startup.log"

:: Make sure n8n is installed globally via npm (npm install -g n8n)
echo [%DATE% %TIME%] Starting n8n >> %LOGFILE%
"C:\Program Files\nodejs\node.exe" "%USERPROFILE%\AppData\Roaming\npm\node_modules\n8n\bin\n8n" start >> %LOGFILE% 2>&1
