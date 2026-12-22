@echo off
setlocal

set "PORT=9222"
set "PROFILE=C:\chrome-taobao"
set "CHROME=C:\Program Files\Google\Chrome\Application\chrome.exe"
if not exist "%CHROME%" set "CHROME=C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"
if not exist "%CHROME%" set "CHROME=%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"

if not exist "%CHROME%" (
    echo Chrome not found. Please check the installation path.
    pause
    exit /b 1
)

if not exist "%PROFILE%" mkdir "%PROFILE%"

echo Starting Chrome...
echo Debug port: %PORT%
echo Profile: %PROFILE%
start "" "%CHROME%" --remote-debugging-port=%PORT% --user-data-dir="%PROFILE%" --no-first-run --new-window "https://www.taobao.com"

timeout /t 3 /nobreak >nul
echo.
echo Chrome started. Log in to Taobao, then run taobao_reviews.py in PyCharm.
echo If port 9222 is not reachable, close all Chrome windows and run this file again.
echo.
pause
endlocal
