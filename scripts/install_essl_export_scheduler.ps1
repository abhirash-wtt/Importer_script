# Register daily Task Scheduler job for eSSL -> Excel export (pywinauto).
#
# Default: 4 runs per day. Each run saves Excel only.
# The importer task runs 5 minutes later and only uploads.
#
#   Each run exports yesterday+today (ESSL_EXPORT_WINDOW_DAYS=2 in .env).
#   A later run sends the same days again; the API upserts, so a punch that
#   landed just after one save is included in the next save.
#
#     10:50  → punches from 00:00 through the morning (send at 10:55)
#     15:55  → punches from 10:56 through 15:55 (send at 16:00)
#     19:55  → punches from 15:56 through 19:55 (send at 20:00)
#     23:55  → punches from 19:56 through 23:55 (send at 00:00)
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install_essl_export_scheduler.ps1
#   powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install_essl_export_scheduler.ps1 -Unregister
#   powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install_essl_export_scheduler.ps1 -DailyTimes 10:50,15:55,19:55,23:55

param(
    [string]$TaskName = "DDO-eSSL-Export",
    [string[]]$DailyTimes = @("10:50", "15:55", "19:55", "23:55"),
    # Legacy single-time alias (if set, overrides DailyTimes to one value)
    [string]$At = "",
    [switch]$Unregister,
    [switch]$SkipSync
)

$ErrorActionPreference = "Stop"
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$Root = Split-Path -Parent $ScriptDir
$Script = Join-Path $Root "scripts\essl_export.py"

function Find-Python {
    foreach ($dir in @(
        "${env:ProgramFiles}\Python313",
        "${env:ProgramFiles}\Python312",
        "${env:ProgramFiles}\Python311",
        "${env:ProgramFiles}\Python310",
        "${env:LOCALAPPDATA}\Programs\Python\Python313",
        "${env:LOCALAPPDATA}\Programs\Python\Python312",
        "${env:LOCALAPPDATA}\Programs\Python\Python311",
        "${env:LOCALAPPDATA}\Programs\Python\Python310"
    )) {
        $exe = Join-Path $dir "python.exe"
        if (Test-Path $exe) { return $exe }
    }
    $cmd = Get-Command python -ErrorAction SilentlyContinue
    if ($cmd -and $cmd.Source -notmatch 'WindowsApps') { return $cmd.Source }
    throw "Python 3 was not found. Re-run Setup.bat."
}

if ($Unregister) {
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
    Write-Host "Unregistered $TaskName"
    exit 0
}

if (-not (Test-Path $Script)) {
    throw "essl_export.py not found in $Root\scripts"
}

if ($At) {
    $DailyTimes = @($At)
}

# Export only. DDO-Attendance-Importer uploads separately and waits for this task if needed.
$Python = Find-Python
$argsList = "`"$Script`""
if ($SkipSync) { $argsList += " --skip-sync" }

$action = New-ScheduledTaskAction `
    -Execute $Python `
    -Argument $argsList `
    -WorkingDirectory $Root

$trigger = foreach ($time in $DailyTimes) {
    New-ScheduledTaskTrigger -Daily -At $time
}

$settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable `
    -MultipleInstances IgnoreNew
$principal = New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive -RunLevel Limited

$timesLabel = $DailyTimes -join ", "
$description = "Export attendance Excel from eSSL eTimeTrackLite into D:\Attendance at $timesLabel. Saves only. The importer runs 5 minutes later and only uploads. 4 daily runs: 10:50 (00:00-10:55), 15:55 (10:56-15:55), 19:55 (15:56-19:55), 23:55 (19:56-23:55). Each export is still yesterday+today so the next run refreshes punches that landed after the previous save."

Register-ScheduledTask `
    -TaskName $TaskName `
    -Action $action `
    -Trigger $trigger `
    -Settings $settings `
    -Principal $principal `
    -Description $description `
    -Force | Out-Null

Write-Host "Registered $TaskName at: $timesLabel (export only)"
Write-Host "  action: $Python $argsList"
Write-Host "  dates: From=(today-ESSL_EXPORT_WINDOW_DAYS+1) To=today (rolling window)"
Write-Host "  override: ESSL_REPORT_DATE=YYYY-MM-DD pins the end date; ESSL_EXPORT_WINDOW_DAYS=N sets window size"
Write-Host "Run once now:"
Write-Host "  python scripts\essl_export.py --login-only"
Write-Host "  python scripts\essl_export.py --select-only"
Write-Host "  python scripts\essl_export.py --skip-sync"
Write-Host "  python scripts\essl_export.py"
