<#
.SYNOPSIS
    Uninstalls ONLY Outlook Classic, performs Revo-style cleanup of Outlook registry and data, then reinstalls ONLY Outlook. Word, Excel, and the rest of Office stay installed.

.DESCRIPTION
    Uses the Office Deployment Tool (ODT) ExcludeApp / re-include method to remove only Outlook from the suite, then clean Outlook registry and app data, then re-add Outlook.
    Requires: ODT setup.exe, admin rights, network access to Office CDN (or internal source) for ODT to apply changes.
    See: https://techcommunity.microsoft.com/t5/microsoft-365-blog/excluding-and-re-including-applications-within-the-office-365/ba-p/1250367

.PARAMETER ODTSetupPath
    Path to ODT setup.exe. Required unless default is used.

.PARAMETER ODTConfigPath
    Folder for generated config XML files. Default: script temp or LogPath.

.PARAMETER ProductID
    ODT Product ID (e.g. O365ProPlusRetail, ProPlus2021Volume). If not set, detected from registry.

.PARAMETER RemoveOutlookData
    Also remove Outlook profile registry and app data; user must reconfigure accounts.

.PARAMETER CloseOffice
    Close all Office apps before running ODT. Otherwise only Outlook is closed.

.PARAMETER WhatIf
    Log only; no ODT runs, no registry/file deletes.

.PARAMETER LogPath
    Log directory. Default: $env:ProgramData\OutlookReinstaller\Logs

.PARAMETER Force
    Same as CloseOffice for unattended use.

.EXAMPLE
    .\OutlookReinstaller.ps1 -ODTSetupPath "C:\ODT\setup.exe"
.EXAMPLE
    .\OutlookReinstaller.ps1 -ODTSetupPath "\\share\ODT\setup.exe" -Force
.NOTES
    Exit codes: 0=success, 1=general error, 2=not admin, 3=ODT not found, 4=Office/Outlook still running, 5=ODT exclude failed, 6=ODT re-include failed.
    ODT download: https://www.microsoft.com/en-us/download/details.aspx?id=49117
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter()]
    [string]$ODTSetupPath,
    [Parameter()]
    [string]$ODTConfigPath,
    [Parameter()]
    [string]$ProductID,
    [Parameter()]
    [switch]$RemoveOutlookData,
    [Parameter()]
    [switch]$CloseOffice,
    [Parameter()]
    [string]$LogPath,
    [Parameter()]
    [switch]$Force
)

# Exit codes
$ExitSuccess = 0
$ExitGeneralError = 1
$ExitNotAdmin = 2
$ExitODTNotFound = 3
$ExitOfficeRunning = 4
$ExitODTExcludeFailed = 5
$ExitODTReincludeFailed = 6

$ErrorActionPreference = 'Stop'
if (-not $LogPath) { $LogPath = Join-Path $env:ProgramData 'OutlookReinstaller\Logs' }
$timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$logDir = $LogPath
if (-not (Test-Path $logDir)) { New-Item -ItemType Directory -Path $logDir -Force | Out-Null }
$logFile = Join-Path $logDir "OutlookReinstaller_$timestamp.log"
$TranscriptPath = Join-Path $logDir "Transcript_$timestamp.txt"

function Write-Log { param([string]$Message) $msg = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] $Message"; Write-Host $msg; Add-Content -Path $logFile -Value $msg -ErrorAction SilentlyContinue }
function Test-Administrator {
    $current = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($current)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

# Pre-flight: admin
$isAdmin = Test-Administrator
if (-not $isAdmin) {
    Write-Log "ERROR: This script must be run as Administrator."
    exit $ExitNotAdmin
}

try { Start-Transcript -Path $TranscriptPath -Append } catch { }
Write-Log "Outlook Reinstaller started. WhatIf=$WhatIf"

# Resolve ODT path (allow default if not specified)
$setupExe = $ODTSetupPath
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $setupExe) {
    $defaultSetup = Join-Path $scriptDir 'setup.exe'
    if (Test-Path $defaultSetup) { $setupExe = $defaultSetup }
}
if (-not $setupExe -or -not (Test-Path $setupExe)) {
    Write-Log "ERROR: ODT setup.exe not found. Set -ODTSetupPath or place setup.exe in the script directory."
    exit $ExitODTNotFound
}
Write-Log "Using ODT: $setupExe"

$configDir = $ODTConfigPath
if (-not $configDir) { $configDir = $logDir }

# Run ODT with timeout so script never hangs; returns exit code or $null on timeout/kill
function Invoke-ODTWithTimeout {
    param([string]$SetupExe, [string]$ConfigPath, [int]$TimeoutMinutes = 30)
    $odtStdout = Join-Path $env:TEMP "odt_stdout_$(Get-Date -Format yyyyMMddHHmmss).txt"
    $odtStderr = Join-Path $env:TEMP "odt_stderr_$(Get-Date -Format yyyyMMddHHmmss).txt"
    $proc = Start-Process -FilePath $SetupExe -ArgumentList "/configure `"$ConfigPath`"" -PassThru -NoNewWindow -RedirectStandardOutput $odtStdout -RedirectStandardError $odtStderr
    Write-Log "Waiting on setup.exe (process ID $($proc.Id)). If it hangs, end this process in Task Manager to abort. Timeout: $TimeoutMinutes min."
    $startTime = Get-Date
    $deadline = $startTime.AddMinutes($TimeoutMinutes)
    $lastProgress = $startTime
    while (-not $proc.HasExited) {
        if ((Get-Date) -gt $deadline) {
            Write-Log "ODT timed out after $TimeoutMinutes minutes. Stopping process ID $($proc.Id)..."
            Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
            Start-Sleep -Seconds 2
            return $null
        }
        if (((Get-Date) - $lastProgress).TotalSeconds -ge 90) {
            $elapsed = [int]((Get-Date) - $startTime).TotalMinutes
            Write-Log "Still waiting for ODT (process ID $($proc.Id))... $elapsed min elapsed."
            $lastProgress = (Get-Date)
        }
        Start-Sleep -Seconds 10
    }
    $code = $proc.ExitCode
    if ($null -eq $code) { $code = -1 }
    # Capture ODT output
    $stdout = if (Test-Path $odtStdout) { (Get-Content $odtStdout -Raw -ErrorAction SilentlyContinue) } else { '' }
    $stderr = if (Test-Path $odtStderr) { (Get-Content $odtStderr -Raw -ErrorAction SilentlyContinue) } else { '' }
    if ($stdout) { Write-Log "ODT stdout: $($stdout.Trim())" }
    if ($stderr) { Write-Log "ODT stderr: $($stderr.Trim())" }
    # Check common ODT log locations and dump the most recent log tail on failure
    $odtLogLocations = @("$env:TEMP", "$env:WINDIR\Temp")
    $allRecentLogs = @()
    foreach ($loc in $odtLogLocations) {
        $recentLogs = Get-ChildItem -Path $loc -Filter '*.log' -ErrorAction SilentlyContinue |
            Where-Object { $_.LastWriteTime -gt $startTime } | Sort-Object LastWriteTime -Descending | Select-Object -First 3
        foreach ($logFile in $recentLogs) {
            Write-Log "ODT log found: $($logFile.FullName) (modified $($logFile.LastWriteTime))"
            $allRecentLogs += $logFile
        }
    }
    # If ODT failed or we got -1, find the log that has the bootstrapper result (not OFFICECL telemetry) and dump its tail
    $odtLogTail = ''
    if (($null -eq $code -or $code -ne 0) -and $allRecentLogs.Count -gt 0) {
        $newestLog = $allRecentLogs | Sort-Object LastWriteTime -Descending | Select-Object -First 1
        foreach ($candidate in $allRecentLogs) {
            try {
                $sample = Get-Content -Path $candidate.FullName -Tail 30 -ErrorAction Stop | Out-String
                if ($sample -match 'Bootstrapper Finished|UniversalBootstrapper\.Application|Data\.ExitCode') {
                    $newestLog = $candidate
                    break
                }
            } catch { }
        }
        try {
            $lines = Get-Content -Path $newestLog.FullName -Tail 120 -ErrorAction Stop
            $odtLogTail = $lines -join "`n"
            Write-Log "=== ODT log tail ($($newestLog.Name)) ===`n$odtLogTail`n=== end ==="
            if ($odtLogTail -match '17002|17004|C2RClient returned a failing exit code') {
                Write-Log "ODT log shows C2R error 17002/17004. Common causes: Office apps still running, corrupted ClickToRun files (e.g. C2RUI*.dll), or disk/access issues. Close all Office apps, try -CloseOffice, or run ODT from an elevated CMD."
            }
            if ($odtLogTail -match 'Failing PreReq.*SXS|PreReqResult.*SXS|"ErrorCode":\s*1603') {
                $parsedExitCode = $null
                if ($odtLogTail -match 'Data\.ExitCode[^:]*:\s*(\d+)') { $parsedExitCode = [int]$Matches[1] }
                elseif ($odtLogTail -match '"ExitCode":\s*"?(\d+)"?') { $parsedExitCode = [int]$Matches[1] }
                if ($null -ne $parsedExitCode -and ($null -eq $code -or $code -eq -1)) { $code = $parsedExitCode }
                Write-Log "ODT log shows prereq failure SXS / exit 1603 (Side-by-Side / Visual C++). Try: install or repair Visual C++ Redistributable (latest from Microsoft), run Windows Update, or Control Panel -> Microsoft Office -> Modify -> Online Repair."
            }
            if ($null -eq $code -or $code -eq -1) {
                if ($odtLogTail -match 'Data\.ExitCode[^:]*:\s*(\d+)') { $code = [int]$Matches[1] }
                elseif ($odtLogTail -match '"ExitCode":\s*"?(\d+)"?') { $code = [int]$Matches[1] }
            }
        } catch { Write-Log "Could not read ODT log: $($_.Exception.Message)" }
        if ($null -eq $code -or $code -eq -1) {
            foreach ($candidate in $allRecentLogs) {
                if ($candidate.FullName -eq $newestLog.FullName) { continue }
                try {
                    $content = Get-Content -Path $candidate.FullName -Tail 150 -ErrorAction Stop | Out-String
                    if ($content -match 'Data\.ExitCode[^:]*:\s*(\d+)') { $code = [int]$Matches[1]; break }
                    if ($content -match '"ExitCode":\s*"?(\d+)"?') { $code = [int]$Matches[1]; break }
                } catch { }
            }
        }
    }
    return $code
}

# Detect Product ID, Channel, Version, and current ExcludedApps from registry
$configPath = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
$detectedProductId = $null
$currentExcludedApps = @()
$detectedChannel = $null
$detectedVersion = $null
$detectedPlatform = $null

# Channel GUID to name mapping
$channelMap = @{
    '492350f6-3a01-4f97-b9c0-c7c6ddf67d60' = 'Current'
    '55336b82-a18d-4dd6-b5f6-9e5095c314a6' = 'MonthlyEnterprise'
    '7ffbc6bf-bc32-4f92-8982-f9dd17fd3114' = 'SemiAnnual'
    'b8f9b850-328d-4355-9145-c59439a0c4cf' = 'SemiAnnualPreview'
    '64256afe-f5d9-4f86-8936-8840a6a4f5be' = 'CurrentPreview'
    '5440fd1f-7ecb-4221-8110-145efaa6372f' = 'BetaChannel'
}

# Full-suite Product IDs (prefer over OutlookRetail/standalone when re-adding Outlook)
$suiteProductIds = @('O365ProPlusRetail','O365BusinessRetail','ProPlus2021Volume','ProPlus2019Volume','O365ProPlusRetail_Substrate')

if (Test-Path $configPath) {
    try {
        $props = Get-ItemProperty -Path $configPath -ErrorAction SilentlyContinue
        if ($props) {
            $candidates = @()
            foreach ($p in $props.PSObject.Properties) {
                if ($p.Name -like '*.ExcludedApps') {
                    $pidCandidate = $p.Name -replace '\.ExcludedApps$',''
                    $val = $p.Value
                    $excludedList = @()
                    if ($null -ne $val) {
                        if ($val -is [array]) { $excludedList = @($val | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
                        else { $excludedList = @(($val -split '[,;]') | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
                    }
                    $hasOutlook = $excludedList | Where-Object { $_ -ieq 'Outlook' }
                    if ($hasOutlook) { $candidates += @{ ProductId = $pidCandidate; ExcludedApps = $excludedList; IsSuite = ($suiteProductIds -contains $pidCandidate) } }
                }
            }
            if ($candidates.Count -gt 0) {
                $preferred = $candidates | Where-Object { $_.IsSuite } | Select-Object -First 1
                if (-not $preferred) { $preferred = $candidates[0] }
                $detectedProductId = $preferred.ProductId
                $currentExcludedApps = $preferred.ExcludedApps
            }
            # Detect Channel from CDNBaseUrl or UpdateChannel
            $cdnUrl = $props.CDNBaseUrl
            if ($cdnUrl -and $cdnUrl -match '([a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12})') {
                $channelGuid = $matches[1]
                $detectedChannel = $channelMap[$channelGuid]
            }
            if (-not $detectedChannel -and $props.UpdateChannel) {
                if ($props.UpdateChannel -match '([a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12})') {
                    $detectedChannel = $channelMap[$matches[1]]
                }
            }
            $detectedVersion = $props.VersionToReport
            if ($props.Platform) { $detectedPlatform = $props.Platform }
        }
    } catch { Write-Log "Could not read ClickToRun Configuration: $_" }
}

if (-not $detectedProductId) { $detectedProductId = $ProductID }
if (-not $detectedProductId) { $detectedProductId = 'O365ProPlusRetail' }
$productId = $detectedProductId
# Always send a Channel; ODT can fail with -1 when Channel is missing on configure. Default to Current when registry has none.
$channelAttr = " Channel=`"$(if ($detectedChannel) { $detectedChannel } else { 'Current' })`""
# Use explicit version from registry when available (MatchInstalled can fail in some VMs/configs)
$versionAttr = if ($detectedVersion) { " Version=`"$detectedVersion`"" } else { ' Version="MatchInstalled"' }
# Match installed Office architecture (ODT fails with SXS/1603 if 32-bit Office but we send 64-bit or vice versa)
if ($detectedPlatform -eq 'x86') { $officeClientEdition = '32' }
elseif ($detectedPlatform -eq 'x64') { $officeClientEdition = '64' }
else { $officeClientEdition = if ([Environment]::Is64BitOperatingSystem) { '64' } else { '32' } }
$editionAttr = " OfficeClientEdition=`"$officeClientEdition`""
Write-Log "Product ID: $productId. Current excluded apps: $($currentExcludedApps -join ', ')"
Write-Log "Detected Channel: $detectedChannel. Detected Version: $detectedVersion. Architecture: $officeClientEdition-bit$(if ($detectedPlatform) { ' (from registry)' } else { ' (from OS)' })"

# Phase 1: Close Outlook or all Office
$officeProcesses = @('outlook','winword','excel','powerpnt','msaccess','mspub','onenote','lync','teams','groove')
$toClose = if ($CloseOffice -or $Force) { $officeProcesses } else { @('outlook') }
foreach ($proc in $toClose) {
    $p = Get-Process -Name $proc -ErrorAction SilentlyContinue
    if ($p) {
        if (-not $WhatIf) {
            Stop-Process -Name $proc -Force -ErrorAction SilentlyContinue
            Write-Log "Closed process: $proc"
        } else { Write-Log "WhatIf: would close $proc" }
    }
}
if (-not $WhatIf) { Start-Sleep -Seconds 2 }
# Check Outlook still running
$outlookRunning = Get-Process -Name outlook -ErrorAction SilentlyContinue
if ($outlookRunning) {
    Write-Log "ERROR: Outlook is still running. Close it and re-run, or use -CloseOffice / -Force."
    exit $ExitOfficeRunning
}

# Registry paths used for Phase 3 backup and cleanup (backup must run before ODT exclude so keys still exist)
$regBackupDir = $logDir
$hiveCu = 'HKCU:\Software\Microsoft\Office'
$outlookKeys = @("$hiveCu\16.0\Outlook", "$hiveCu\15.0\Outlook")
$profilesKey = 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Windows Messaging Subsystem\Profiles'
function Backup-OutlookRegistryKeys {
    if (-not $WhatIf) { Write-Log "Backing up Outlook registry keys (if present) to $regBackupDir..." }
    foreach ($key in $outlookKeys + @($profilesKey)) {
        if ((Test-Path $key) -and -not $WhatIf) {
            $safeName = ($key -replace '[^\w\.]','_') + "_$timestamp.reg"
            $backupFile = Join-Path $regBackupDir $safeName
            $regPath = $key -replace '^HKCU:\\','HKEY_CURRENT_USER\'
            try {
                Start-Process -FilePath 'reg.exe' -ArgumentList 'export', $regPath, "`"$backupFile`"", '/y' -Wait -NoNewWindow
                Write-Log "Backed up registry: $key -> $backupFile"
            } catch { Write-Log "Backup warning for $key : $_" }
        }
    }
}

# Phase 2: Exclude Outlook via ODT (skip if already excluded)
$outlookAlreadyExcluded = $currentExcludedApps | Where-Object { $_ -ieq 'Outlook' }
if ($outlookAlreadyExcluded) {
    Write-Log "Outlook is already excluded from the Office installation. Skipping ODT exclude step."
} else {
    # Stop any running C2R client before exclude (helps avoid error 17002)
    Get-Process -Name OfficeC2RClient -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 2
    $excludeOutlookApps = @('Outlook') + ($currentExcludedApps | Where-Object { $_ -ne 'Outlook' } | Select-Object -Unique)
    $excludeLines = ($excludeOutlookApps | ForEach-Object { "      <ExcludeApp ID=`"$_`" />" }) -join "`n"
    $xmlExclude = @"
<Configuration>
  <Add$versionAttr$channelAttr$editionAttr>
    <Product ID="$productId">
      <Language ID="MatchInstalled" />
$excludeLines
    </Product>
  </Add>
  <Display Level="None" AcceptEULA="TRUE" />
</Configuration>
"@
    $configExcludePath = Join-Path $configDir "ExcludeOutlook_$timestamp.xml"
    if (-not $WhatIf) {
        Set-Content -Path $configExcludePath -Value $xmlExclude -Encoding UTF8
        Write-Log "Generated exclude XML:`n$xmlExclude"
        # Backup Outlook registry keys before ODT exclude (ODT may remove them; backup must run while keys exist)
        Backup-OutlookRegistryKeys
        Write-Log "Running ODT to exclude Outlook: $setupExe /configure $configExcludePath"
        $exitCode = Invoke-ODTWithTimeout -SetupExe $setupExe -ConfigPath $configExcludePath
        if ($null -eq $exitCode -or $exitCode -ne 0) {
            $exitMsg = if ($null -eq $exitCode) { 'unknown' } else { $exitCode }
            Write-Log "ERROR: ODT exclude Outlook failed (exit code: $exitMsg)."
            if ($exitCode -eq -1) { Write-Log "Exit -1 often means a system-level error (e.g. process crash). Check Event Viewer -> Application for Office/ClickToRun errors." }
            Write-Log "To see ODT's error: run from an elevated CMD: `"$setupExe`" /configure `"$configExcludePath`""
            exit $ExitODTExcludeFailed
        }
        Write-Log "ODT exclude Outlook completed successfully."
    } else { Write-Log "WhatIf: would run ODT exclude with config containing ExcludeApp Outlook" }
}

# Phase 3: Revo-style Outlook-only cleanup (backup if not already done before exclude, then remove keys and folders)
Backup-OutlookRegistryKeys

if (-not $WhatIf) {
    foreach ($key in $outlookKeys) {
        if (Test-Path $key) {
            try {
                Remove-Item -Path $key -Recurse -Force
                Write-Log "Removed registry key: $key"
            } catch { Write-Log "Warning removing $key : $_" }
        }
    }
    if ($RemoveOutlookData -and (Test-Path $profilesKey)) {
        try {
            Remove-Item -Path $profilesKey -Recurse -Force
            Write-Log "Removed Outlook profiles key: $profilesKey"
        } catch { Write-Log "Warning removing $profilesKey : $_" }
    }
}

$outlookLocalPath = Join-Path $env:LOCALAPPDATA 'Microsoft\Outlook'
$outlookRoamingPath = Join-Path $env:APPDATA 'Microsoft\Outlook'
if (Test-Path $outlookLocalPath) {
    if ($WhatIf) { Write-Log "WhatIf: would remove $outlookLocalPath" } else {
        try {
            Remove-Item -Path $outlookLocalPath -Recurse -Force
            Write-Log "Removed folder: $outlookLocalPath"
        } catch { Write-Log "Warning: $outlookLocalPath : $_" }
    }
}
if ($RemoveOutlookData -and (Test-Path $outlookRoamingPath)) {
    if (-not $WhatIf) {
        try {
            Remove-Item -Path $outlookRoamingPath -Recurse -Force
            Write-Log "Removed folder: $outlookRoamingPath"
        } catch { Write-Log "Warning: $outlookRoamingPath : $_" }
    }
}

# Phase 4: Build and run "re-include Outlook" config (same exclusions minus Outlook)
# Stop lingering C2R client and restart ClickToRunSvc (helps avoid error 17002)
Write-Log "Stopping any running OfficeC2RClient and restarting ClickToRunSvc before re-include..."
Get-Process -Name OfficeC2RClient -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 2
try { Restart-Service -Name ClickToRunSvc -Force -ErrorAction Stop; Start-Sleep -Seconds 5; Write-Log "ClickToRunSvc restarted." } catch { Write-Log "Could not restart ClickToRunSvc: $_" }

$reincludeExcluded = $currentExcludedApps | Where-Object { $_ -ne 'Outlook' } | Select-Object -Unique
$reincludeLines = if ($reincludeExcluded) { ($reincludeExcluded | ForEach-Object { "      <ExcludeApp ID=`"$_`" />" }) -join "`n" } else { '' }
$xmlReinclude = @"
<Configuration>
  <Add$versionAttr$channelAttr$editionAttr>
    <Product ID="$productId">
      <Language ID="MatchInstalled" />
$reincludeLines
    </Product>
  </Add>
  <Display Level="None" AcceptEULA="TRUE" />
</Configuration>
"@
$configReincludePath = Join-Path $configDir "ReincludeOutlook_$timestamp.xml"
if (-not $WhatIf) {
    Set-Content -Path $configReincludePath -Value $xmlReinclude -Encoding UTF8
    Write-Log "Generated re-include XML:`n$xmlReinclude"
    Write-Log "Running ODT to re-include Outlook: $setupExe /configure $configReincludePath"
    $exitCodeReinclude = Invoke-ODTWithTimeout -SetupExe $setupExe -ConfigPath $configReincludePath
    if ($null -eq $exitCodeReinclude -or $exitCodeReinclude -ne 0) {
        $exitMsgReinclude = if ($null -eq $exitCodeReinclude) { 'unknown' } else { $exitCodeReinclude }
        Write-Log "ERROR: ODT re-include Outlook failed (exit code: $exitMsgReinclude)."
        if ($exitCodeReinclude -eq -1) { Write-Log "Exit -1 often means a system-level error (e.g. process crash). Check Event Viewer -> Application for Office/ClickToRun errors." }
        Write-Log "To see ODT's error: run from an elevated CMD: `"$setupExe`" /configure `"$configReincludePath`""
        exit $ExitODTReincludeFailed
    }
    Write-Log "ODT re-include Outlook completed successfully."
} else { Write-Log "WhatIf: would run ODT re-include (config without ExcludeApp Outlook)" }

Write-Log "Outlook Reinstaller finished successfully. Consider restarting the computer."
exit $ExitSuccess
