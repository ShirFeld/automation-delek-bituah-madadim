# Registers the daily check (auto_check.py) in Windows Task Scheduler.
# Runs at 09:30, 13:00 and 16:30, also while the computer is locked (the user must be signed in,
# because Outlook and Chrome run in the user's session). A run missed while the computer was off
# starts as soon as it is back on.
# Run again after moving the project folder. To remove: Unregister-ScheduledTask -TaskName "UpdateDelek daily check"

$ErrorActionPreference = 'Stop'
$taskName = 'UpdateDelek daily check'
$project = $PSScriptRoot
$pythonw = Join-Path $project '.venv\Scripts\pythonw.exe'
if (-not (Test-Path $pythonw)) { throw "pythonw.exe not found: $pythonw" }

$action = New-ScheduledTaskAction -Execute $pythonw -Argument '"auto_check.py"' -WorkingDirectory $project
$triggers = '09:30', '13:00', '16:30' | ForEach-Object { New-ScheduledTaskTrigger -Daily -At $_ }
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
    -ExecutionTimeLimit (New-TimeSpan -Hours 1) -MultipleInstances IgnoreNew
$principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited

Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $triggers -Settings $settings `
    -Principal $principal -Description 'Daily check: fuel, mandatory insurance and indices (auto_check.py)' -Force | Out-Null

Get-ScheduledTask -TaskName $taskName | Get-ScheduledTaskInfo | Select-Object TaskName, NextRunTime
