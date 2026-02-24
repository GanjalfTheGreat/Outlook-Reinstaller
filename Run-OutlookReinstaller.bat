@echo off
:: One-click launcher for Outlook Reinstaller. Run as Administrator.
:: Place setup.exe (ODT) in the same folder or set path below.
set "SCRIPTDIR=%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPTDIR%OutlookReinstaller.ps1" %*
if errorlevel 1 (
    echo.
    echo Script exited with an error. See debug-5e2557.log in this folder for details.
) else (
    echo.
    echo Done. Outlook reinstall completed successfully.
)
pause
