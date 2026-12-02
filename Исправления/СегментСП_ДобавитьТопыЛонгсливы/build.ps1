# Сборка ДобавитьМоделиВСегмент.epf из src\ (платформа 8.3.12, любая файловая база;
# если -Base не указан, создается пустая база во временной папке).
param(
    [string]$Base,
    [string]$Platform = 'C:\Program Files (x86)\1cv8\8.3.12.1790\bin\1cv8.exe'
)
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$Name = 'ДобавитьМоделиВСегмент'
$src  = Join-Path $root 'src'
$epf  = Join-Path $root "$Name.epf"
$log  = Join-Path $env:TEMP "build_$Name.log"

if (-not $Base) {
    $Base = Join-Path $env:TEMP 'empty_base_8312'
    if (-not (Test-Path (Join-Path $Base '1Cv8.1CD'))) {
        $p = Start-Process $Platform -ArgumentList "CREATEINFOBASE File=`"$Base`" /Out `"$log`"" -PassThru -Wait
        if ($p.ExitCode -ne 0) { Get-Content $log; throw 'Не удалось создать пустую базу' }
    }
}

$p = Start-Process $Platform -ArgumentList "DESIGNER /F `"$Base`" /DisableStartupDialogs /DisableStartupMessages /LoadExternalDataProcessorOrReportFromFiles `"$src\$Name.xml`" `"$epf`" /Out `"$log`"" -PassThru -Wait
Get-Content $log
if ($p.ExitCode -ne 0) { throw "Сборка завершилась с кодом $($p.ExitCode)" }
Get-Item $epf | Select-Object FullName, Length, LastWriteTime
