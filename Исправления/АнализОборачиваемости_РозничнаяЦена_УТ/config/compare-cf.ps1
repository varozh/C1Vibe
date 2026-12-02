# Проверка .cf так, как его увидит администратор: файловая база с конфигурацией рабочей базы (live.cf),
# сравнение с .cf доработки (/CompareCfg, отчёт сравнения в файл).
#   compare-cf.ps1 -Work <рабочий каталог> -Cf <.cf доработки> [-NewBase]
param(
    [Parameter(Mandatory)][string]$Work,
    [Parameter(Mandatory)][string]$Cf,
    [switch]$NewBase,
    [string]$Platform = 'C:\Program Files (x86)\1cv8\8.3.12.1790\bin\1cv8.exe'
)
$ErrorActionPreference = 'Stop'
$sw = [Diagnostics.Stopwatch]::StartNew()
function Run([string[]]$a, [string]$title, [int]$min = 30) {
    $log = "$Work\$title.log"
    $p = Start-Process $Platform -ArgumentList ($a + @('/DisableStartupDialogs', '/DisableStartupMessages', '/Out', "`"$log`"")) -PassThru
    if (-not $p.WaitForExit($min * 60 * 1000)) { try { $p.Kill() } catch {}; Write-Host "$title`: не завершился за $min мин, остановлен"; return [pscustomobject]@{ Code = -1; Out = '' } }
    $out = if (Test-Path $log) { (Get-Content $log -Encoding Default) -join "`n" } else { '' }
    Write-Host ("{0}: код {1}, {2:n0} c {3}" -f $title, $p.ExitCode, $sw.Elapsed.TotalSeconds, $out)
    return [pscustomobject]@{ Code = $p.ExitCode; Out = $out }
}
$ib = "$Work\cmpib"
if ($NewBase -or -not (Test-Path "$ib\1Cv8.1CD")) {
    if (Test-Path $ib) { Remove-Item $ib -Recurse -Force }
    Run @('CREATEINFOBASE', "File=`"$ib`";Locale=ru_RU") 'cmp-create' | Out-Null
    $r = Run @('DESIGNER', '/F', "`"$ib`"", '/LoadCfg', "`"$Work\live.cf`"") 'cmp-loadcfg'; if ($r.Code -ne 0) { throw 'загрузка live.cf' }
}
$rep = "$Work\compare.txt"; Remove-Item $rep -ErrorAction SilentlyContinue
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/CompareCfg', '-FirstConfigurationType', 'MainConfiguration',
    '-SecondConfigurationType', 'File', '-SecondFile', "`"$Cf`"", '-ReportType', 'Brief', '-ReportFormat', 'txt', '-ReportFile', "`"$rep`"") 'cmp-compare' 15
if (Test-Path $rep) { Get-Content $rep -Encoding Default | Select-Object -First 60 }
