@echo off
REM ===== p265: Rivera Recorder - meeting PC auto start (run ONCE on the meeting PC) =====
REM Every Mon-Sat at 08:57 it opens Chrome with the Rivera Recorder. At 09:00 it records the meeting
REM video by itself (camera or the whole screen with Meet sound), stops at 09:30, uploads, and the
REM ERP mails everyone the video + transcript + notes. Camera / microphone / screen are allowed
REM automatically only in this separate Chrome profile (RiveraRecorder), not in your normal Chrome.
setlocal EnableDelayedExpansion
title Rivera Recorder - auto start setup
set "DIR=%LOCALAPPDATA%\RiveraRecorder"
if not exist "%DIR%" mkdir "%DIR%"

set "CH=%ProgramFiles%\Google\Chrome\Application\chrome.exe"
if not exist "%CH%" set "CH=%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"
if not exist "%CH%" set "CH=%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"
if not exist "%CH%" set "CH=%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe"
if not exist "%CH%" (
  echo Google Chrome / Microsoft Edge was not found. Install Chrome and run this file again.
  pause & exit /b 1
)

echo.
echo  What should be recorded at the morning meeting?
echo    1 = Google Meet on this PC (whole screen + Meet sound + microphone)  [recommended]
echo    2 = Camera + microphone of this PC (people in the room)
choice /c 12 /n /m "  Press 1 or 2: "
if errorlevel 2 (set "SRC=cam") else (set "SRC=screen")

set "URL=https://riverasalesindia-del.github.io/rivera-quote-studio/recorder.html?auto=%SRC%&s=09:00&e=09:30&days=1-6"

> "%DIR%\start.cmd" (
  echo @echo off
  echo powercfg /change standby-timeout-ac 0 ^>nul 2^>^&1
  echo start "" "%CH%" --user-data-dir="%DIR%\profile" --no-first-run --no-default-browser-check --use-fake-ui-for-media-stream --auto-select-desktop-capture-source="Entire screen" --autoplay-policy=no-user-gesture-required --new-window "!URL!"
)

schtasks /Create /F /TN "Rivera Recorder - morning meeting" /SC WEEKLY /D MON,TUE,WED,THU,FRI,SAT /ST 08:57 /TR "\"%DIR%\start.cmd\"" >nul
if errorlevel 1 (
  echo Could not create the daily task. Right-click this file and choose "Run as administrator".
  pause & exit /b 1
)

echo.
echo  Done. Every Mon-Sat at 08:57 the Rivera Recorder opens by itself.
echo  NOW: Chrome opens once - sign in with your ERP login there (only this one time).
echo  Keep this PC switched on and logged in for the morning meeting.
call "%DIR%\start.cmd"
echo.
pause
