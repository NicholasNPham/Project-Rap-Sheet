@echo off
rem Starts Rap Sheet from this folder with its own .venv, so a desktop shortcut
rem works without opening PowerShell and changing directory first.
rem
rem Run it signed in as the Windows account that owns the Rap Sheet secrets
rem (rap-sheet-ccis, rap-sheet-stac). Credential Manager is per user, so any
rem other account has no logins and main.py stops before signing in.
rem
rem With no arguments it runs --watch, the 30 minute loop the server is for,
rem so a plain double-click does the right thing. Any arguments replace that
rem and go to main.py as given, so "start_rap_sheet.bat --limit 1" is still a
rem single test pass.

rem %~dp0 is this file's own folder, wherever the repo was cloned.
cd /d "%~dp0"

if "%~1"=="" (
    ".venv\Scripts\python.exe" main.py --watch
) else (
    ".venv\Scripts\python.exe" main.py %*
)

rem Keeps the window open after main.py ends, so an error message can be
rem read instead of the window closing on it.
echo.
echo Rap Sheet has stopped. Read any message above, then press a key to close this window.
pause >nul
