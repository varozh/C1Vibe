param(
    [string]$OfficeIP = '109.195.203.146'
)

$ErrorActionPreference = 'Stop'
$workVpnName = 'WORK BL'
$happPath = Join-Path $env:ProgramFiles 'Happ\Happ.exe'
$logPath = Join-Path $PSScriptRoot 'connect.log'
$ipServices = @('https://api.ipify.org', 'https://ifconfig.me/ip')

function Write-Log([string]$Message) {
    Add-Content -LiteralPath $logPath -Value "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') $Message" -Encoding UTF8
}

function Get-PhysicalDefaultRoute {
    $physicalIndexes = @(Get-NetAdapter -Physical | Where-Object Status -eq 'Up' | Select-Object -ExpandProperty ifIndex)
    Get-NetRoute -DestinationPrefix '0.0.0.0/0' -AddressFamily IPv4 -ErrorAction SilentlyContinue |
        Where-Object { $_.NextHop -ne '0.0.0.0' -and $_.InterfaceIndex -in $physicalIndexes } |
        Sort-Object { $_.RouteMetric + $_.InterfaceMetric } |
        Select-Object -First 1
}

function Get-DirectPublicIP {
    $route = Get-PhysicalDefaultRoute
    if (-not $route) { return $null }

    $sourceIP = Get-NetIPAddress -InterfaceIndex $route.InterfaceIndex -AddressFamily IPv4 -ErrorAction SilentlyContinue |
        Where-Object { $_.AddressState -eq 'Preferred' -and $_.IPAddress -notlike '169.254.*' } |
        Select-Object -First 1 -ExpandProperty IPAddress
    if (-not $sourceIP) { return $null }

    foreach ($service in $ipServices) {
        $result = & curl.exe --interface $sourceIP --noproxy '*' -sS --max-time 7 $service 2>$null
        if ($LASTEXITCODE -ne 0) { continue }

        $value = "$result".Trim()
        $parsed = $null
        if ([Net.IPAddress]::TryParse($value, [ref]$parsed) -and $parsed.AddressFamily -eq [Net.Sockets.AddressFamily]::InterNetwork) {
            return $value
        }
    }
    return $null
}

$mutex = New-Object Threading.Mutex($false, 'Local\VpnAutoByLocation')
if (-not $mutex.WaitOne(0)) { exit 0 }

try {
    Start-Sleep -Seconds 5
    Write-Log 'Started'

    $publicIP = $null
    for ($attempt = 1; $attempt -le 4 -and -not $publicIP; $attempt++) {
        $publicIP = Get-DirectPublicIP
        if (-not $publicIP -and $attempt -lt 4) { Start-Sleep -Seconds 5 }
    }
    if (-not $publicIP) { throw 'Could not determine the direct public IP address' }

    if ($publicIP -eq $OfficeIP) {
        Write-Log "Office detected: $publicIP"
        $vpn = Get-VpnConnection -Name $workVpnName
        if ($vpn.ConnectionStatus -eq 'Connected') {
            & rasdial.exe $workVpnName /disconnect | Out-Null
            Write-Log "$workVpnName disconnected"
        }
    }
    else {
        Write-Log "Home detected: $publicIP"
        try {
            $vpn = Get-VpnConnection -Name $workVpnName
            if ($vpn.ConnectionStatus -eq 'Disconnected') {
                $credentialPath = Join-Path $PSScriptRoot 'work-vpn-credential.xml'
                if (-not (Test-Path -LiteralPath $credentialPath)) {
                    throw 'WORK BL credentials are not saved. Run Set-WorkVpnCredential.ps1 once'
                }

                $credential = Import-Clixml -LiteralPath $credentialPath
                $password = $credential.GetNetworkCredential().Password
                try {
                    & rasdial.exe $workVpnName $credential.UserName $password | Out-Null
                    $rasdialExit = $LASTEXITCODE
                }
                finally {
                    $password = $null
                    $credential = $null
                }
                if ($rasdialExit -ne 0) { throw "Could not connect $workVpnName, rasdial exit code $rasdialExit" }
            }

            $connected = $false
            for ($i = 0; $i -lt 30; $i++) {
                $vpn = Get-VpnConnection -Name $workVpnName
                if ($vpn.ConnectionStatus -eq 'Connected') {
                    $connected = $true
                    break
                }
                Start-Sleep -Seconds 1
            }
            if (-not $connected) { throw "$workVpnName did not connect in time" }

            $route = $null
            for ($i = 0; $i -lt 15 -and -not $route; $i++) {
                $route = Get-NetRoute -DestinationPrefix '10.0.0.0/8' -PolicyStore ActiveStore -ErrorAction SilentlyContinue |
                    Where-Object InterfaceAlias -eq $workVpnName |
                    Select-Object -First 1
                if (-not $route) { Start-Sleep -Seconds 1 }
            }
            if (-not $route) { throw "Route 10.0.0.0/8 is missing on $workVpnName" }
            Write-Log "$workVpnName connected and route 10.0.0.0/8 is present"
        }
        catch {
            Write-Log "ERROR: $($_.Exception.Message). Happ will still be started"
        }
    }

    if (-not (Test-Path -LiteralPath $happPath)) { throw "Happ was not found at $happPath" }
    if (Get-Process -Name 'Happ' -ErrorAction SilentlyContinue) {
        Write-Log 'Happ is already running'
    }
    else {
        Start-Process -FilePath $happPath
        Write-Log 'Happ started'
    }
}
catch {
    Write-Log "ERROR: $($_.Exception.Message)"
    exit 1
}
finally {
    $mutex.ReleaseMutex()
    $mutex.Dispose()
}
