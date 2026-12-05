@echo off
rem Launch dist\VbeComplete.exe. It has no main window, only a tray icon.
rem Wait 2 seconds and verify the process is alive: a GUI app that dies silently
rem looks like "a window flashed and nothing happened".
rem Keep echo text free of bare parentheses; save this file with CRLF.
setlocal
set "EXE=%~dp0dist\VbeComplete.exe"

if not exist "%EXE%" goto nobuild

start "" "%EXE%"

ping -n 3 127.0.0.1 >nul 2>nul
rem findstr, not find: Git for Windows ships a Unix find that wins on PATH and
rem swallows the /i switch, making this check fail even when the app is alive.
tasklist /fi "imagename eq VbeComplete.exe" /fo csv /nh 2>nul | findstr /i /c:"VbeComplete.exe" >nul
if errorlevel 1 goto died

echo.
echo   VbeComplete C# is running.
echo.
echo   It has no main window. Look for the tray icon in the overflow area
echo   near the clock - you may need to click the small arrow to see it.
echo   Right-click that icon to exit, or run stop-cs.bat.
echo.
ping -n 4 127.0.0.1 >nul 2>nul
endlocal
exit /b 0

:died
echo.
echo [VbeComplete] Launch failed - no process after 2 seconds.
echo ------------------------------------------------------------
echo Rebuild with build.bat and run again from a console window to see the error.
pause
endlocal
exit /b 1

:nobuild
echo.
echo [VbeComplete] dist\VbeComplete.exe not found.
echo Run build.bat first - it compiles and publishes the exe.
echo.
pause
endlocal
exit /b 1
