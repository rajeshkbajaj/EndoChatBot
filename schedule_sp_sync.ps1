# schedule_sp_sync.ps1
# =====================================================================
# Run this script ONCE (as Administrator) to register the daily 6 AM
# SharePoint sync as a Windows Scheduled Task.
#
# Usage:
#   Right-click PowerShell → "Run as Administrator"
#   cd to the project folder
#   .\schedule_sp_sync.ps1
# =====================================================================

$ProjectRoot = $PSScriptRoot
$PythonExe   = Join-Path $ProjectRoot ".venv\Scripts\python.exe"
$ScriptPath  = Join-Path $ProjectRoot "sp_sync_job.py"
$LogDir      = Join-Path $ProjectRoot "logs"
$TaskName   = "EndoscopyChatBot_SP_Sync"

if (-not (Test-Path $PythonExe)) {
    throw "Project venv not found. Run start_app.bat once to create it, then retry."
}
if (-not (Test-Path $ScriptPath)) {
    throw "SharePoint sync script not found: $ScriptPath"
}

# Create log directory if not present
if (-not (Test-Path $LogDir)) { New-Item -ItemType Directory -Path $LogDir | Out-Null }

# Build the action — runs:  python sp_sync_job.py  >> logs\scheduler.log 2>&1
$Action = New-ScheduledTaskAction `
    -Execute $PythonExe `
    -Argument "`"$ScriptPath`"" `
    -WorkingDirectory (Split-Path $ScriptPath)

# Trigger: every day at 06:00 AM
$Trigger = New-ScheduledTaskTrigger -Daily -At "06:00AM"

# Settings: run whether user is logged on or not, restart on failure
$Settings = New-ScheduledTaskSettingsSet `
    -ExecutionTimeLimit (New-TimeSpan -Hours 1) `
    -RestartCount 2 `
    -RestartInterval (New-TimeSpan -Minutes 5) `
    -StartWhenAvailable `
    -RunOnlyIfNetworkAvailable

# Principal: run as current user, highest privileges
$Principal = New-ScheduledTaskPrincipal `
    -UserId ([System.Security.Principal.WindowsIdentity]::GetCurrent().Name) `
    -LogonType S4U `
    -RunLevel Highest

# Remove existing task with same name if present
if (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue) {
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
    Write-Host "Removed existing task: $TaskName"
}

# Register the new task
Register-ScheduledTask `
    -TaskName  $TaskName `
    -Action    $Action `
    -Trigger   $Trigger `
    -Settings  $Settings `
    -Principal $Principal `
    -Description "Daily 6 AM sync of SharePoint folder to local cache for EndoscopyChatBot"

Write-Host ""
Write-Host "========================================================"
Write-Host " Task registered: $TaskName"
Write-Host " Runs daily at:   06:00 AM"
Write-Host " Python:          $PythonExe"
Write-Host " Script:          $ScriptPath"
Write-Host " Logs:            $LogDir\sp_sync_YYYYMMDD.log"
Write-Host "========================================================"
Write-Host ""
Write-Host "To test immediately (run now):"
Write-Host "  Start-ScheduledTask -TaskName '$TaskName'"
Write-Host ""
Write-Host "To view in Task Scheduler GUI:"
Write-Host "  taskschd.msc"
Write-Host ""
Write-Host "To remove the task later:"
Write-Host "  Unregister-ScheduledTask -TaskName '$TaskName' -Confirm:`$false"
