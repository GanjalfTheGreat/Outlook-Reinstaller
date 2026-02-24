@echo off
:: Same as Run-OutlookReinstaller.bat but closes ALL Office apps (Word, Excel, etc.) before ODT. Use if you get error 17002/17004.
set "SCRIPTDIR=%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPTDIR%OutlookReinstaller.ps1" -CloseOffice %*
if errorlevel 1 (
    echo.
    echo Script exited with an error. See debug-5e2557.log in this folder for details.
) else (
    echo.
    echo Done. Outlook reinstall completed successfully.
)
pause
