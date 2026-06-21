@echo off
cd /d "%~dp0"
set LOGFILE="watcher_startup.log"

:: Replace these generic paths with the actual paths in your deployment environment
set INPUT_DIR="%USERPROFILE%\Desktop\Converter 1\watched_input"
set OUTPUT_DIR="%USERPROFILE%\Desktop\Converter 1\watched_output"
set EXCEL_DIR="%USERPROFILE%\Desktop\Converter 1\watched_excel"

echo [%DATE% %TIME%] Waiting for input directory to be accessible... >> %LOGFILE%
:LOOP
if exist %INPUT_DIR% (
    echo [%DATE% %TIME%] Input directory found. >> %LOGFILE%
    goto START_WATCHER
)
timeout /t 5 /nobreak >nul
goto LOOP

:START_WATCHER
echo [%DATE% %TIME%] Starting watcher.py >> %LOGFILE%
"%USERPROFILE%\AppData\Local\Python\pythoncore-3.14-64\python.exe" watcher.py --input %INPUT_DIR% --output %OUTPUT_DIR% --excel %EXCEL_DIR% >> %LOGFILE% 2>&1
