# Price War - automatic runs (made by SCHEDULE DAILY RUN.bat)
#   07:30 every day         : full check - 80% revenue SKUs on marketplaces + all QC apps
#   every 40 minutes, all day: Top 50 revenue SKUs + all QC apps
# Runs hidden, also on battery, wakes the laptop from sleep, and catches up a missed run.
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$vbs  = Join-Path $root "run_hidden.vbs"

foreach ($old in "QC Price Tracker daily", "Price War - daily 80pc", "Price War - Top 50 every 2 hours", "Price War - Top 50 every 40 min") {
    Unregister-ScheduledTask -TaskName $old -Confirm:$false -ErrorAction SilentlyContinue
}

$set = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
       -StartWhenAvailable -WakeToRun -MultipleInstances IgnoreNew `
       -ExecutionTimeLimit (New-TimeSpan -Minutes 100)

function Add-Run($name, $tier, $times) {
    $action = New-ScheduledTaskAction -Execute "wscript.exe" -Argument ('"' + $vbs + '" --tier ' + $tier) -WorkingDirectory $root
    $trig = $times | ForEach-Object { New-ScheduledTaskTrigger -Daily -At $_ }
    Register-ScheduledTask -TaskName $name -Action $action -Trigger $trig -Settings $set `
        -Description "Price War (Nat Habit price parity) - $root" -Force | Out-Null
    $i = Get-ScheduledTask -TaskName $name | Get-ScheduledTaskInfo
    Write-Host ("  OK  {0,-36} next run: {1}" -f $name, $i.NextRunTime)
}

$d = [datetime]::Today
Add-Run "Price War - daily 80pc" "80" @($d.AddHours(7.5))
# Top 50: every 40 minutes, round the clock (one daily trigger that repeats every 40 min for 24 h)
$name = "Price War - Top 50 every 40 min"
Unregister-ScheduledTask -TaskName "Price War - Top 50 every 2 hours" -Confirm:$false -ErrorAction SilentlyContinue
$action = New-ScheduledTaskAction -Execute "wscript.exe" -Argument ('"' + $vbs + '" --tier top50') -WorkingDirectory $root
$trig = New-ScheduledTaskTrigger -Daily -At $d.AddMinutes(5)
$trig.Repetition = (New-ScheduledTaskTrigger -Once -At $d.AddMinutes(5) -RepetitionInterval (New-TimeSpan -Minutes 40) `
                    -RepetitionDuration (New-TimeSpan -Hours 24)).Repetition
Register-ScheduledTask -TaskName $name -Action $action -Trigger $trig -Settings $set `
    -Description "Price War (Nat Habit price parity) - $root" -Force | Out-Null
$i = Get-ScheduledTask -TaskName $name | Get-ScheduledTaskInfo
Write-Host ("  OK  {0,-36} next run: {1}" -f $name, $i.NextRunTime)

# Amazon live check (separate tab): every ASIN at 10 pincodes, 2 times a day
$name = "Price War - Amazon live check"
$action = New-ScheduledTaskAction -Execute "wscript.exe" -Argument ('"' + $vbs + '" --amazon-live') -WorkingDirectory $root
$trig = @((New-ScheduledTaskTrigger -Daily -At $d.AddHours(9).AddMinutes(47)), (New-ScheduledTaskTrigger -Daily -At $d.AddHours(17).AddMinutes(47)))
$aset = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -WakeToRun `
        -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Hours 3)
Register-ScheduledTask -TaskName $name -Action $action -Trigger $trig -Settings $aset `
    -Description "Price War - Amazon live check - $root" -Force | Out-Null
$i = Get-ScheduledTask -TaskName $name | Get-ScheduledTaskInfo
Write-Host ("  OK  {0,-36} next run: {1}" -f $name, $i.NextRunTime)

# "Check price now" button on the dashboard: a small listener that runs all the time (starts at log-on)
$name = "Price War - check now listener"
$action = New-ScheduledTaskAction -Execute "wscript.exe" -Argument ('"' + (Join-Path $root "run_listener.vbs") + '"') -WorkingDirectory $root
$trig = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME
$lset = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable `
        -MultipleInstances IgnoreNew -ExecutionTimeLimit ([TimeSpan]::Zero)
Register-ScheduledTask -TaskName $name -Action $action -Trigger $trig -Settings $lset `
    -Description "Price War - answers the Check price now button - $root" -Force | Out-Null
Get-CimInstance Win32_Process -Filter "Name like 'python%'" -ErrorAction SilentlyContinue |
    Where-Object { $_.CommandLine -like "*check_now_listener.py*" } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
Start-Process wscript.exe -ArgumentList ('"' + (Join-Path $root "run_listener.vbs") + '"') -WorkingDirectory $root
Write-Host ("  OK  {0,-36} started now, and at every log-on" -f $name)
