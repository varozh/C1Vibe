# Собирает .cf Розницы с отчетом БЛ_АнализЭффективностиММ и обработкой БЛ_АРММаркетингSMSМегафон
# (пункты в подменю «Отчеты → Маркетинг» интерфейса «Полный») на основе актуальной конфигурации рабочей базы.
# Шаги: /DumpCfg и /DumpConfigToFiles рабочей базы -> build-config.ps1 по свежей выгрузке -> /LoadCfg в новую
# файловую базу -> частичная загрузка только измененных файлов -> проверка модулей -> /DumpCfg.
#   make-cf.ps1 -Work <рабочий каталог> -Cf <путь к .cf> [-Config mcp-retail\config.json]
param(
    [Parameter(Mandatory)][string]$Work,
    [Parameter(Mandatory)][string]$Cf,
    [string]$Config = 'D:\002_BASE\Vibe\mcp-retail\config.json',
    [string]$Platform = 'C:\Program Files (x86)\1cv8\8.3.12.1790\bin\1cv8.exe',
    [switch]$UseExistingLive   # не выгружать рабочую базу повторно, если live.cf и live уже есть в -Work
)
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$sw = [Diagnostics.Stopwatch]::StartNew()
New-Item -ItemType Directory -Force $Work | Out-Null
function Run([string[]]$a, [string]$title) {
    $log = "$Work\$title.log"
    $p = Start-Process $Platform -ArgumentList ($a + @('/DisableStartupDialogs', '/DisableStartupMessages', '/Out', "`"$log`"")) -PassThru
    if (-not $p.WaitForExit(40 * 60 * 1000)) { try { $p.Kill() } catch {}; throw "$title`: конфигуратор не завершился за 40 мин" }
    $out = if (Test-Path $log) { (Get-Content $log -Encoding Default) -join "`n" } else { '' }
    Write-Host ("{0}: код {1}, {2:n0} c" -f $title, $p.ExitCode, $sw.Elapsed.TotalSeconds)
    return [pscustomobject]@{ Code = $p.ExitCode; Out = $out }
}

# 1. Рабочая база: .cf и XML
$cfg = Get-Content $Config -Raw -Encoding UTF8 | ConvertFrom-Json
$b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR((ConvertTo-SecureString ([string]$cfg.passwordEnc)))
try { $pwd1c = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($b) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b) }
$srv = @('DESIGNER', '/S', "`"$($cfg.server)\$($cfg.ref)`"", '/N', "`"$($cfg.user)`"", '/P', "`"$pwd1c`"")
$liveCf = "$Work\live.cf"; $live = "$Work\live"
if ($UseExistingLive -and (Test-Path $liveCf) -and (Test-Path "$live\Configuration.xml")) {
    Write-Host "берем уже выгруженные $liveCf и $live"
} else {
    $r = Run ($srv + @('/DumpCfg', "`"$liveCf`"")) 'live-dumpcfg'; if ($r.Code -ne 0) { throw "выгрузка cf рабочей базы: $($r.Out)" }
    if (Test-Path $live) { Remove-Item $live -Recurse -Force }
    $r = Run ($srv + @('/DumpConfigToFiles', "`"$live`"")) 'live-dumpxml'; if ($r.Code -ne 0) { throw "выгрузка XML рабочей базы: $($r.Out)" }
}

# 2. XML доработки по свежей выгрузке (Configuration.xml и интерфейс — из нее)
& (Join-Path $here 'build-config.ps1') -DumpRoot $live
$part = "$Work\part"
if (Test-Path $part) { Remove-Item $part -Recurse -Force }
robocopy (Join-Path $here 'src') $part /E /NFL /NDL /NJH /NJS /NP | Out-Null
# Configuration.xml загружается вместе с корнем: без корневых файлов Ext (модули приложения, сеанса, внешнего
# соединения) частичная загрузка их удаляет. Подкаталоги Ext (Help, Splash) и ParentConfigurations не берем.
# Справка и заставка: Help.xml / Splash.xml в списке, их файлы (Ext\Help\*, Ext\Splash\*) — рядом, но не в списке
# (в списке платформа их не принимает), иначе частичная загрузка удаляет справку и заставку конфигурации.
Get-ChildItem "$live\Ext" -File | Where-Object { $_.Name -notmatch '^ParentConfigurations' } | ForEach-Object {
    New-Item -ItemType Directory -Force "$part\Ext" | Out-Null; Copy-Item $_.FullName "$part\Ext\$($_.Name)" }
foreach ($d in 'Help', 'Splash') { if (Test-Path "$live\Ext\$d") { Copy-Item "$live\Ext\$d" "$part\Ext\$d" -Recurse } }
$files = Get-ChildItem $part -Recurse -File | ForEach-Object { $_.FullName.Substring($part.Length + 1) } |
    Where-Object { $_ -notmatch '^Ext\\(Help|Splash)\\' }
[IO.File]::WriteAllText("$Work\part.txt", ($files -join "`r`n"), $utf8Bom)
Write-Host "файлов для частичной загрузки: $($files.Count)"

# 3. Файловая база из .cf рабочей базы + частичная загрузка
$ib = "$Work\cfib"
if (Test-Path $ib) { Remove-Item $ib -Recurse -Force }
Start-Process $Platform -ArgumentList @('CREATEINFOBASE', "File=`"$ib`";Locale=ru_RU", '/Out', "`"$Work\create.log`"") -Wait | Out-Null
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/LoadCfg', "`"$liveCf`"") 'loadcfg'; if ($r.Code -ne 0) { throw "загрузка cf: $($r.Out)" }
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/LoadConfigFromFiles', "`"$part`"", '-listFile', "`"$Work\part.txt`"") 'partial'
Write-Host $r.Out
if ($r.Code -ne 0) { throw 'частичная загрузка не удалась' }
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/CheckModules', '-ThickClientOrdinaryApplication', '-Server', '-ExternalConnection') 'check'
$mine = $r.Out -split "`n" | Where-Object { $_ -match 'БЛ_АнализЭффективностиММ|БЛ_АРММаркетингSMSМегафон' }
Write-Host "ошибок в новых объектах: $(if ($mine) { "`n" + ($mine -join "`n") } else { 'нет' }); строк в логе проверки: $(($r.Out -split "`n").Count)"
if ($mine) { throw 'ошибки компиляции в доработке' }
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/DumpCfg', "`"$Cf`"") 'dumpcfg'; if ($r.Code -ne 0) { throw "выгрузка cf: $($r.Out)" }
$chk = "$Work\c"; if (Test-Path $chk) { Remove-Item $chk -Recurse -Force }
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/DumpConfigToFiles', "`"$chk`"") 'dumpcheck'
Write-Host "готово: $Cf"
