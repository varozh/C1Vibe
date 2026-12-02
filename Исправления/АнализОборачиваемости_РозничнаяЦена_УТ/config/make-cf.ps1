# Собирает .cf УТ с доработкой на основе свежей выгрузки рабочей базы (dump-live.ps1 -> <Work>\live.cf, <Work>\live):
# build-config.ps1 -> /LoadCfg live.cf в новую файловую базу -> частичная загрузка файлов доработки -> проверка
# модулей -> /DumpCfg -> выгрузка результата в XML для сверки с рабочей базой.
#   make-cf.ps1 -Work <рабочий каталог> -Cf <путь к .cf>
param(
    [Parameter(Mandatory)][string]$Work,
    [Parameter(Mandatory)][string]$Cf,
    [string]$Platform = 'C:\Program Files (x86)\1cv8\8.3.12.1790\bin\1cv8.exe'
)
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$sw = [Diagnostics.Stopwatch]::StartNew()
$live = "$Work\live"
function Run([string[]]$a, [string]$title) {
    $log = "$Work\$title.log"
    $p = Start-Process $Platform -ArgumentList ($a + @('/DisableStartupDialogs', '/DisableStartupMessages', '/Out', "`"$log`"")) -PassThru
    if (-not $p.WaitForExit(60 * 60 * 1000)) { try { $p.Kill() } catch {}; throw "$title`: конфигуратор не завершился за 60 мин" }
    $out = if (Test-Path $log) { (Get-Content $log -Encoding Default) -join "`n" } else { '' }
    Write-Host ("{0}: код {1}, {2:n0} c" -f $title, $p.ExitCode, $sw.Elapsed.TotalSeconds)
    return [pscustomobject]@{ Code = $p.ExitCode; Out = $out }
}

# 1. XML доработки + корень конфигурации
& (Join-Path $here 'build-config.ps1') -DumpRoot $live
$part = "$Work\part"
if (Test-Path $part) { Remove-Item $part -Recurse -Force }
robocopy (Join-Path $here 'src') $part /E /NFL /NDL /NJH /NJS /NP | Out-Null
# Configuration.xml грузится вместе с корневыми файлами Ext (иначе частичная загрузка удалит модули приложения,
# сеанса, внешнего соединения, справку и заставку). Help.xml/Splash.xml — в списке, каталоги Help/Splash — рядом
# без списка. ParentConfigurations не трогаем.
$rootExt = Get-ChildItem "$live\Ext" -File | Where-Object { $_.Name -notmatch '^ParentConfigurations' }
New-Item -ItemType Directory -Force "$part\Ext" | Out-Null
foreach ($f in $rootExt) { Copy-Item $f.FullName "$part\Ext\$($f.Name)" }
foreach ($d in 'Help', 'Splash') { if (Test-Path "$live\Ext\$d") { robocopy "$live\Ext\$d" "$part\Ext\$d" /E /NFL /NDL /NJH /NJS /NP | Out-Null } }
$files = @(Get-Content (Join-Path $here 'files.txt') -Encoding UTF8) + @($rootExt | ForEach-Object { "Ext\$($_.Name)" })
[IO.File]::WriteAllText("$Work\part.txt", ($files -join "`r`n"), $utf8Bom)
Write-Host "файлов для частичной загрузки: $($files.Count)"

# 2. Файловая база из .cf рабочей базы + частичная загрузка
$ib = "$Work\cfib"
if (Test-Path $ib) { Remove-Item $ib -Recurse -Force }
$r = Run @('CREATEINFOBASE', "File=`"$ib`";Locale=ru_RU") 'create'
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/LoadCfg', "`"$Work\live.cf`"") 'loadcfg'; if ($r.Code -ne 0) { throw "загрузка cf: $($r.Out)" }
# Ссылочные значения в варианте схемы (GUID элементов) загружаются ссылками, только если конфигурация базы данных
# уже содержит эти справочники — иначе становятся строками. Поэтому сначала обновляем конфигурацию БД.
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/UpdateDBCfg') 'updatedb'; if ($r.Code -ne 0) { throw "обновление БД: $($r.Out)" }
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/LoadConfigFromFiles', "`"$part`"", '-listFile', "`"$Work\part.txt`"") 'partial'
Write-Host $r.Out
if ($r.Code -ne 0) { throw 'частичная загрузка не удалась' }
$tpl = "Reports\БЛ_АнализОборачиваемостиВыпущеннойПродукции\Templates\ОсновнаяСхемаКомпоновкиДанных\Ext\Template.xml"
$tc = "$Work\tplcheck"; if (Test-Path $tc) { Remove-Item $tc -Recurse -Force }
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/DumpConfigToFiles', "`"$tc`"") 'dumptpl'
$strRefs = ([regex]::Matches([IO.File]::ReadAllText("$tc\$tpl"), 'xsi:type="xs:string">[0-9a-f]{8}-')).Count
Write-Host "ссылок, ставших строками, в варианте: $strRefs"
if ($strRefs -gt 0) { throw 'значения по умолчанию в варианте загрузились строками' }
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/CheckModules', '-ThickClientOrdinaryApplication', '-Server', '-ExternalConnection') 'check'
$mine = $r.Out -split "`n" | Where-Object { $_ -match 'БЛ_АнализОборачиваемости|БЛ_НепринятыеПеремещения' }
Write-Host "ошибок в отчётах:$(if ($mine) { "`n" + ($mine -join "`n") } else { 'нет' })"
if ($mine) { throw 'ошибки компиляции в доработке' }
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/DumpCfg', "`"$Cf`"") 'dumpcfg'; if ($r.Code -ne 0) { throw "выгрузка cf: $($r.Out)" }

# Сравнение с конфигурацией рабочей базы, как при объединении у администратора: загрузка из XML прощает
# ошибки скобок/запятых в Interface.bin, а сравнение на них падает («Ошибка формата потока»).
& (Join-Path $here 'compare-cf.ps1') -Work $Work -Cf $Cf -NewBase | Tee-Object -Variable cmpOut | Out-Host
$cmpText = ($cmpOut | Out-String)
if ($cmpText -match 'Ошибка формата потока' -or $cmpText -notmatch 'Интерфейс\.Полный') { throw 'сравнение с рабочей конфигурацией: ошибка или нет интерфейса «Полный» в отличиях' }

# 3. Сверка: выгрузка результата в XML
$chk = "$Work\c"; if (Test-Path $chk) { Remove-Item $chk -Recurse -Force }
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/DumpConfigToFiles', "`"$chk`"") 'dumpcheck'; if ($r.Code -ne 0) { throw "выгрузка XML: $($r.Out)" }
Write-Host "готово: $Cf"
