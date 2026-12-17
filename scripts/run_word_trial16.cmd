@echo off
setlocal
set "PY=%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
if not exist "%PY%" (
 echo Python 3.11 not found. No action taken.
 pause
 exit /b 1
)
echo Save your work and close all Word windows first.
choice /C YN /M "Run one blank-document Word test"
if not "%ERRORLEVEL%"=="1" exit /b 1
set "OUT=%~dp0word-result-%RANDOM%-%RANDOM%.json"
if exist "%OUT%" exit /b 1
"%PY%" -I "%~dp0paperfit_word_trial16.py" --confirm-idle > "%OUT%"
set "RC=%ERRORLEVEL%"
if exist "%OUT%" type "%OUT%"
echo Result file: "%OUT%"
pause
exit /b %RC%
