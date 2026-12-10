<#
.SYNOPSIS
    Creates (or removes) the three scheduled portfolio reports.

.DESCRIPTION
    Daily   - Monday to Thursday at 4:45 PM (Friday is covered by the weekly report)
    Weekly  - Friday at 4:45 PM
    Monthly - checks every day at 5:15 PM and only runs on the first weekday of the month
              (Windows' PowerShell tools have no built-in monthly trigger, so the script
              itself decides whether today is the day)

    Also removes the old Phase 1 task 'Portfolio Weekly Check-in' if it exists.

.EXAMPLE
    .\Register-ReportTasks.ps1            # create or update all three
    .\Register-ReportTasks.ps1 -Remove    # delete all three

.NOTES
    The tasks run as YOU and only while you are signed in. Phase 2 moves them to a
    dedicated service account. "-ExecutionPolicy Bypass" is temporary until Phase 2
    signs the scripts.
#>
param([switch]$Remove)

$script = Join-Path $PSScriptRoot 'Run-PortfolioReport.ps1'
$names  = @('Portfolio Report - Daily', 'Portfolio Report - Weekly', 'Portfolio Report - Monthly')

# Old Phase 1 task
if (Get-ScheduledTask -TaskName 'Portfolio Weekly Check-in' -ErrorAction SilentlyContinue) {
    Unregister-ScheduledTask -TaskName 'Portfolio Weekly Check-in' -Confirm:$false
    Write-Host "Removed old task 'Portfolio Weekly Check-in'." -ForegroundColor Yellow
}

if ($Remove) {
    foreach ($n in $names) {
        if (Get-ScheduledTask -TaskName $n -ErrorAction SilentlyContinue) {
            Unregister-ScheduledTask -TaskName $n -Confirm:$false
            Write-Host "Removed '$n'." -ForegroundColor Yellow
        }
    }
    return
}

if (-not (Test-Path $script)) { throw "Can't find $script. Keep this file in the same folder as Run-PortfolioReport.ps1." }

$options = New-ScheduledTaskSettingsSet -StartWhenAvailable -WakeToRun `
             -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
             -ExecutionTimeLimit (New-TimeSpan -Minutes 20)

function New-ReportAction([string]$ExtraArgs) {
    return New-ScheduledTaskAction -Execute 'powershell.exe' `
        -Argument "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$script`" $ExtraArgs" `
        -WorkingDirectory $PSScriptRoot
}

$plan = @(
    @{ Name = $names[0]; Args = '-Mode Daily';
       Trigger = (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday, Tuesday, Wednesday, Thursday -At '4:45PM');
       Desc = 'Daily portfolio report (Mon-Thu).' },
    @{ Name = $names[1]; Args = '-Mode Weekly';
       Trigger = (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Friday -At '4:45PM');
       Desc = 'Weekly portfolio report (Fri).' },
    @{ Name = $names[2]; Args = '-Mode Monthly -OnlyOnFirstBusinessDay';
       Trigger = (New-ScheduledTaskTrigger -Daily -At '5:15PM');
       Desc = 'Monthly portfolio report. Checks daily, runs on the first weekday of the month.' }
)

foreach ($p in $plan) {
    Register-ScheduledTask -TaskName $p.Name -Description $p.Desc `
        -Action (New-ReportAction $p.Args) -Trigger $p.Trigger -Settings $options -Force | Out-Null
    Write-Host "Scheduled '$($p.Name)'." -ForegroundColor Green
}

Write-Host ''
Write-Host 'If the computer is off or asleep at a scheduled time, the report runs as soon as it can afterwards.'
Get-ScheduledTask -TaskName $names | Select-Object TaskName, State,
    @{ n = 'NextRun'; e = { (Get-ScheduledTaskInfo -TaskName $_.TaskName).NextRunTime } } | Format-Table -AutoSize
