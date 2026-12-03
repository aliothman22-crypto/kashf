@echo off
title Deploy Debt App to Firebase
cd /d "%~dp0"

echo [1/4] Checking Node.js...
where npm >nul 2>&1
if errorlevel 1 goto nonode

echo [2/4] Checking Firebase tools...
where firebase >nul 2>&1
if not errorlevel 1 goto login
echo Installing firebase-tools (one time)...
call npm install -g firebase-tools
if errorlevel 1 goto fail

:login
echo [3/4] Logging in to Firebase (a browser window will open)...
call firebase login
if errorlevel 1 goto fail
call firebase use kasf-b98a2
if errorlevel 1 goto fail

echo [4/4] Deploying rules and website...
call firebase deploy --only firestore:rules,hosting
if errorlevel 1 goto fail

echo.
echo DONE. Open the Hosting URL shown above, for example https://kasf-b98a2.web.app
pause
exit /b 0

:nonode
echo.
echo Node.js is not installed. Download the LTS version from https://nodejs.org
echo Install it, close this window, then run deploy.bat again.
pause
exit /b 1

:fail
echo.
echo Something failed. Copy the error text above and send it.
pause
exit /b 1
