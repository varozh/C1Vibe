# Выгружает конфигурацию рабочей базы УТ (bl-isoflex/trade): .cf и XML. Только чтение.
#   dump-live.ps1 -Work <рабочий каталог>
param(
    [Parameter(Mandatory)][string]$Work,
    [string]$Config = 'D:\002_BASE\Vibe\mcp-trade\config.json',
    [string]$Platform = 'C:\Program Files (x86)\1cv8\8.3.12.1790\bin\1cv8.exe'
)
$ErrorActionPreference = 'Stop'
$sw = [Diagnostics.Stopwatch]::StartNew()
New-Item -ItemType Directory -Force $Work | Out-Null
function Run([string[]]$a, [string]$title) {
    $log = "$Work\$title.log"
    $p = Start-Process $Platform -ArgumentList ($a + @('/DisableStartupDialogs', '/DisableStartupMessages', '/Out', "`"$log`"")) -PassThru
    if (-not $p.WaitForExit(60 * 60 * 1000)) { try { $p.Kill() } catch {}; throw "$title`: конфигуратор не завершился за 60 мин" }
    $out = if (Test-Path $log) { (Get-Content $log -Encoding Default) -join "`n" } else { '' }
    Write-Host ("{0}: код {1}, {2:n0} c {3}" -f $title, $p.ExitCode, $sw.Elapsed.TotalSeconds, $out)
    if ($p.ExitCode -ne 0) { throw "$title не удалось" }
}
$cfg = Get-Content $Config -Raw -Encoding UTF8 | ConvertFrom-Json
$b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR((ConvertTo-SecureString ([string]$cfg.passwordEnc)))
try { $pwd1c = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($b) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b) }
$srv = @('DESIGNER', '/S', "`"$($cfg.server)\$($cfg.ref)`"", '/N', "`"$($cfg.user)`"", '/P', "`"$pwd1c`"")
Run ($srv + @('/DumpCfg', "`"$Work\live.cf`"")) 'live-dumpcfg'
if (Test-Path "$Work\live") { Remove-Item "$Work\live" -Recurse -Force }
Run ($srv + @('/DumpConfigToFiles', "`"$Work\live`"")) 'live-dumpxml'
Write-Host 'готово'
