$ErrorActionPreference = 'Stop'
$credential = Get-Credential -Message 'Enter the username and password for WORK BL'
if ([string]::IsNullOrWhiteSpace($credential.UserName)) { throw 'Username is required' }
$path = Join-Path $PSScriptRoot 'work-vpn-credential.xml'
$credential | Export-Clixml -LiteralPath $path -Force
Write-Output "WORK BL credentials saved for $env:USERNAME on $env:COMPUTERNAME"
Start-ScheduledTask -TaskName 'VPN by location'
Write-Output 'VPN by location started'
