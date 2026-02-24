# Outlook Reinstaller

Uninstalls **only** Outlook Classic, performs Revo-style cleanup of Outlook registry and app data (with backups), then reinstalls **only** Outlook. Word, Excel, PowerPoint, and the rest of Office remain installed.

Uses the [Office Deployment Tool (ODT)](https://www.microsoft.com/en-us/download/details.aspx?id=49117) with **ExcludeApp** / re-include, per Microsoft: [Excluding and re-including applications within the Office 365 ProPlus Suite](https://techcommunity.microsoft.com/t5/microsoft-365-blog/excluding-and-re-including-applications-within-the-office-365/ba-p/1250367).

## Prerequisites

- **Administrator** rights (script must run elevated).
- **Office Deployment Tool**: Download and extract ODT; place `setup.exe` in the same folder as the script, or provide its path with `-ODTSetupPath`.
- **Network**: ODT needs access to the Office source (Microsoft CDN or internal source) when applying exclude/re-include.
- **Click-to-Run Office**: Script targets Office installed via Click-to-Run (Microsoft 365 / Office 365 / Office 2021, etc.). Product ID is auto-detected from registry when possible.

## One-click usage

1. Place **ODT** `setup.exe` in the same folder as `OutlookReinstaller.ps1` (or set `-ODTSetupPath`).
2. **Run as Administrator**: double-click `Run-OutlookReinstaller.bat`, or right-click and “Run as administrator.”
3. The script will: close Outlook (or all Office if you use `-CloseOffice`/`-Force`), run ODT to exclude Outlook, back up and clean Outlook registry and app data, then run ODT to re-include Outlook. No prompts when run with defaults.

**If you get ODT error 17002/17004:** Right-click **`Run-OutlookReinstaller-CloseOffice.bat`** → Run as administrator. That runs the script with `-CloseOffice` (closes Word, Excel, and all Office apps before ODT).

## Parameters

| Parameter | Description |
|-----------|-------------|
| `-ODTSetupPath` | Path to ODT `setup.exe`. If omitted, script looks for `setup.exe` in the script directory. |
| `-ODTConfigPath` | Folder for generated config XML files. Default: log folder. |
| `-ProductID` | ODT Product ID (e.g. `O365ProPlusRetail`). Auto-detected from registry if not set. |
| `-RemoveOutlookData` | Also remove Outlook profile registry and app data; user must reconfigure mail accounts. |
| `-CloseOffice` | Close all Office apps (Word, Excel, etc.) before ODT. Otherwise only Outlook is closed. |
| `-Force` | Same as `-CloseOffice`; use for unattended runs. |
| `-WhatIf` | Log only; no ODT runs, no registry/file deletes. |
| `-LogPath` | Log directory. Default: `%ProgramData%\OutlookReinstaller\Logs`. |

## Examples

```powershell
# Default: use setup.exe in script folder
.\OutlookReinstaller.ps1

# Specify ODT path and run unattended
.\OutlookReinstaller.ps1 -ODTSetupPath "C:\ODT\setup.exe" -Force

# Also remove Outlook profiles and app data (user reconfigures accounts)
.\OutlookReinstaller.ps1 -ODTSetupPath "\\share\ODT\setup.exe" -RemoveOutlookData -Force

# Preview only (no changes)
.\OutlookReinstaller.ps1 -ODTSetupPath "C:\ODT\setup.exe" -WhatIf
```

## Exit codes

| Code | Meaning |
|------|---------|
| 0 | Success |
| 1 | General error |
| 2 | Not running as Administrator |
| 3 | ODT setup.exe not found |
| 4 | Office/Outlook still running (close and re-run or use `-CloseOffice`/`-Force`) |
| 5 | ODT exclude (uninstall Outlook) step failed |
| 6 | ODT re-include (reinstall Outlook) step failed |

## Troubleshooting

- **ODT exits with -1 / "System error"**: Check the ODT log tail in the script output. If you see **C2R error 17002 or 17004**, common causes are: Office apps still running (close all Office apps or use `-CloseOffice`), corrupted ClickToRun files under `C:\Program Files\Common Files\Microsoft Shared\ClickToRun\`, or disk/access issues. The script now stops any running `OfficeC2RClient` and restarts ClickToRunSvc before re-include.
- **ODT log shows "Failing PreReq: SXS" or exit 1603**: Often caused by **32-bit vs 64-bit mismatch**: ODT fails if you have 32-bit Office but the config requests 64-bit (or vice versa). The script now detects installed Office architecture from the registry (`Platform` at `HKLM\...\ClickToRun\Configuration`) and uses it. If you still see SXS after that, try: install or repair the [Visual C++ Redistributable](https://learn.microsoft.com/en-us/cpp/windows/latest-supported-vc-redist) (x64 and x86), run Windows Update, or **Control Panel → Microsoft Office → Modify → Online Repair**.

## Logs

- Log files and transcript are written to `%ProgramData%\OutlookReinstaller\Logs` (or `-LogPath`).
- Registry backups (`.reg` files) are saved in the same folder before any delete.

## MSP deployment

- Deploy the script and `Run-OutlookReinstaller.bat` to workstations.
- Either copy ODT `setup.exe` into the same folder or set `-ODTSetupPath` in a wrapper script/bat to a network path (e.g. `\\server\share\ODT\setup.exe`).
- Use `-Force` (or `-CloseOffice`) for fully unattended execution; use `-LogPath` to a central share if desired.
- Exit codes can be used with RMM or task sequences for success/failure handling.
