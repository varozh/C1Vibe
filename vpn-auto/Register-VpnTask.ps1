$ErrorActionPreference = 'Stop'
$scriptPath = Join-Path $PSScriptRoot 'Connect-VpnByLocation.ps1'
$userId = [Security.Principal.WindowsIdentity]::GetCurrent().Name
$action = New-ScheduledTaskAction -Execute "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$scriptPath`""
$logonTrigger = New-ScheduledTaskTrigger -AtLogOn -User $userId
$eventClass = Get-CimClass -ClassName MSFT_TaskEventTrigger -Namespace Root/Microsoft/Windows/TaskScheduler
$networkTrigger = New-CimInstance -CimClass $eventClass -ClientOnly
$networkTrigger.Enabled = $true
$networkTrigger.Subscription = '<QueryList><Query Id="0" Path="Microsoft-Windows-NetworkProfile/Operational"><Select Path="Microsoft-Windows-NetworkProfile/Operational">*[System[EventID=10000]]</Select></Query></QueryList>'
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -MultipleInstances IgnoreNew -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Minutes 5)
$principal = New-ScheduledTaskPrincipal -UserId $userId -LogonType Interactive -RunLevel Limited
$task = New-ScheduledTask -Action $action -Trigger @($logonTrigger, $networkTrigger) -Principal $principal -Settings $settings -Description 'Detects office by direct public IP, connects WORK BL at home, then starts Happ.'
Register-ScheduledTask -TaskName 'VPN by location' -InputObject $task -Force
