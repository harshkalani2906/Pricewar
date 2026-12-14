@echo off
schtasks /delete /f /tn "Price War - daily 80pc" >nul 2>&1
schtasks /delete /f /tn "Price War - Top 50 every 2 hours" >nul 2>&1
schtasks /delete /f /tn "Price War - Top 50 every 40 min" >nul 2>&1
schtasks /delete /f /tn "QC Price Tracker daily" >nul 2>&1
schtasks /delete /f /tn "Price War - check now listener" >nul 2>&1
schtasks /delete /f /tn "Price War - Amazon live check" >nul 2>&1
powershell -NoProfile -Command "Get-CimInstance Win32_Process -Filter \"Name like 'python%%'\" | Where-Object { $_.CommandLine -like '*check_now_listener.py*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }" >nul 2>&1
echo  Automatic runs and the Check price now listener stopped.
pause
