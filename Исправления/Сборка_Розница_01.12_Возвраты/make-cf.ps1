# Собирает .cf Розницы на основе актуальной конфигурации рабочей базы + доработки по возвратам
# от 01.12.2026 (apply-all.ps1). Основа - ..\Сборка_Розница_26.11_5задач\make-cf.ps1.
# Шаги:
#  1. /DumpCfg и /DumpConfigToFiles рабочей базы (live.cf, live).
#  2. Копия live -> patched, наложение доработок.
#  3. Файловая база из live.cf + частичная загрузка только изменённых модулей -> /DumpCfg.
#  4. Сверка: выгрузка собранной базы в XML отличается от live только изменёнными модулями,
#     и их текст совпадает с patched.
#  5. Проверка модулей: полная загрузка копии patched в отдельную базу (в копии переименованы
#     дубли глобального контекста, иначе /CheckModules останавливается на них) и /CheckModules.
#   make-cf.ps1 -Work <рабочий каталог> -Cf <путь к .cf> [-SkipLive]
param(
    [Parameter(Mandatory)][string]$Work,
    [Parameter(Mandatory)][string]$Cf,
    [switch]$SkipLive,
    [string]$Apply,   # скрипт наложения доработок; по умолчанию apply-all.ps1 рядом
    [string]$Config = 'D:\002_BASE\Vibe\mcp-retail\config.json',
    [string]$Platform = 'C:\Program Files (x86)\1cv8\8.3.12.1790\bin\1cv8.exe'
)
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$utf8    = New-Object System.Text.UTF8Encoding($false)
$sw = [Diagnostics.Stopwatch]::StartNew()
New-Item -ItemType Directory -Force $Work | Out-Null
function Run([string[]]$a, [string]$title) {
    $log = "$Work\$title.log"
    if (Test-Path $log) { Remove-Item $log -Force }
    $p = Start-Process $Platform -ArgumentList ($a + @('/DisableStartupDialogs', '/DisableStartupMessages', '/Out', "`"$log`"")) -PassThru
    if (-not $p.WaitForExit(60 * 60 * 1000)) { try { $p.Kill() } catch {}; throw "$title`: конфигуратор не завершился за 60 мин" }
    $out = if (Test-Path $log) { (Get-Content $log -Encoding Default) -join "`n" } else { '' }
    Write-Host ("{0}: код {1}, {2:n0} c" -f $title, $p.ExitCode, $sw.Elapsed.TotalSeconds)
    return [pscustomobject]@{ Code = $p.ExitCode; Out = $out }
}
function New-FileIb([string]$ib) {
    if (Test-Path $ib) { Remove-Item $ib -Recurse -Force }
    Start-Process $Platform -ArgumentList @('CREATEINFOBASE', "File=`"$ib`";Locale=ru_RU", '/Out', "`"$ib.create.log`"") -Wait | Out-Null
}
function Mirror([string]$from, [string]$to) {
    robocopy $from $to /MIR /NFL /NDL /NJH /NJS /NP /R:1 /W:1 | Out-Null
    if ($LASTEXITCODE -ge 8) { throw "robocopy $from -> $to : код $LASTEXITCODE" }
}
. (Join-Path (Split-Path -Parent $here) 'ПромокодСуммойНаЧек\config\container.ps1')
function Module-Text([string]$path) {
    if ($path -like '*.bin') { $c = Read-Container $path; $t = $utf8.GetString($c['module'].Data) } else { $t = [IO.File]::ReadAllText($path, $utf8) }
    return $t.TrimStart([char]0xFEFF).Replace("`r`n", "`n")
}

# --- 1. Рабочая база
$liveCf = "$Work\live.cf"; $live = "$Work\live"
if (-not $SkipLive) {
    $cfg = Get-Content $Config -Raw -Encoding UTF8 | ConvertFrom-Json
    $b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR((ConvertTo-SecureString ([string]$cfg.passwordEnc)))
    try { $pwd1c = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($b) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b) }
    $srv = @('DESIGNER', '/S', "`"$($cfg.server)\$($cfg.ref)`"", '/N', "`"$($cfg.user)`"", '/P', "`"$pwd1c`"")
    $r = Run ($srv + @('/DumpCfg', "`"$liveCf`"")) 'live-dumpcfg'; if ($r.Code -ne 0) { throw "выгрузка cf рабочей базы: $($r.Out)" }
    if (Test-Path $live) { Remove-Item $live -Recurse -Force }
    $r = Run ($srv + @('/DumpConfigToFiles', "`"$live`"")) 'live-dumpxml'; if ($r.Code -ne 0) { throw "выгрузка XML рабочей базы: $($r.Out)" }
}

# --- 2. Наложение доработок
$patched = "$Work\patched"
Mirror $live $patched
if (-not $Apply) { $Apply = Join-Path $here 'apply-all.ps1' }
$changed = @(& $Apply -DumpRoot $patched)
if ($changed.Count -eq 0) { throw 'изменённых модулей нет: все правки уже есть в рабочей базе' }
$list = New-Object System.Collections.Generic.List[string]
foreach ($f in $changed) {
    if ($f -match '\\Ext\\[^\\]+$') {
        # xml объекта-владельца модуля: ...\<Объект>\Ext\*.bsl|Form.bin|Template.xml -> ...\<Объект>.xml
        $owner = ($f -replace '\\Ext\\[^\\]+$', '') + '.xml'
        if (-not (Test-Path "$patched\$owner")) { throw "нет $owner" }
        if (-not $list.Contains($owner)) { $list.Add($owner) }
    }
    if (-not $list.Contains($f)) { $list.Add($f) }
}
[IO.File]::WriteAllText("$Work\part.txt", ($list -join "`r`n"), $utf8Bom)
Write-Host "частичная загрузка:`n  $($list -join "`n  ")"

# --- 3. Сборка
$ib = "$Work\cfib"
New-FileIb $ib
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/LoadCfg', "`"$liveCf`"") 'loadcfg'; if ($r.Code -ne 0) { throw "загрузка cf: $($r.Out)" }
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/LoadConfigFromFiles', "`"$patched`"", '-listFile', "`"$Work\part.txt`"") 'partial'
Write-Host $r.Out
if ($r.Code -ne 0) { throw 'частичная загрузка не удалась' }
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/DumpCfg', "`"$Cf`"") 'dumpcfg'; if ($r.Code -ne 0) { throw "выгрузка cf: $($r.Out)" }

# --- 4. Сверка собранной конфигурации с рабочей
$back = "$Work\back"; if (Test-Path $back) { Remove-Item $back -Recurse -Force }
$r = Run @('DESIGNER', '/F', "`"$ib`"", '/DumpConfigToFiles', "`"$back`"") 'dumpback'; if ($r.Code -ne 0) { throw "выгрузка собранной базы: $($r.Out)" }
$diff = New-Object System.Collections.Generic.List[string]
$pictureOnly = 0
$liveFiles = Get-ChildItem $live -Recurse -File | ForEach-Object { $_.FullName.Substring($live.Length + 1) }
$backFiles = Get-ChildItem $back -Recurse -File | ForEach-Object { $_.FullName.Substring($back.Length + 1) }
foreach ($f in (@($liveFiles) + @($backFiles) | Sort-Object -Unique)) {
    if ($f -eq 'ConfigDumpInfo.xml') { continue }
    $a = "$live\$f"; $c2 = "$back\$f"
    if (-not (Test-Path $a) -or -not (Test-Path $c2)) {
        # Новый объект доработки есть только в собранной выгрузке - это ожидаемо, если он в списке изменений
        if (-not (Test-Path $c2) -or $changed -notcontains $f) { Write-Host "есть только в одной выгрузке: $f" }
        $diff.Add($f); continue
    }
    if ((Get-Item $a).Length -eq (Get-Item $c2).Length -and (Get-FileHash $a).Hash -eq (Get-FileHash $c2).Hash) { continue }
    # Картинки в табличных макетах (WMF/EMF в base64) при каждой выгрузке пишутся с разными служебными
    # байтами. Такой файл не считаем изменённым, если размер тот же и отличаются только строки base64.
    if ($f -like '*\Template.xml' -and (Get-Item $a).Length -eq (Get-Item $c2).Length) {
        $la = [IO.File]::ReadAllLines($a); $lb = [IO.File]::ReadAllLines($c2)
        if ($la.Count -eq $lb.Count) {
            $onlyPic = $true
            for ($i = 0; $i -lt $la.Count; $i++) {
                if ($la[$i] -ne $lb[$i] -and -not ($la[$i] -match '^[A-Za-z0-9+/=]+$' -and $lb[$i] -match '^[A-Za-z0-9+/=]+$')) { $onlyPic = $false; break }
            }
            if ($onlyPic) { $pictureOnly++; continue }
        }
    }
    $diff.Add($f)
}
Write-Host "макетов, отличающихся только байтами картинок: $pictureOnly"
$unexpected = @($diff | Where-Object { $changed -notcontains $_ })
$missing    = @($changed | Where-Object { $diff -notcontains $_ })
# Модули (.bsl, Form.bin) должны совпасть с patched текстом; XML платформа может переписать по-своему,
# его отличия только показываем.
$wrong      = @($changed | Where-Object { $_ -notlike '*.xml' -and (Module-Text "$back\$_") -ne (Module-Text "$patched\$_") })
foreach ($x in @($changed | Where-Object { $_ -like '*.xml' })) {
    if ((Module-Text "$back\$x") -ne (Module-Text "$patched\$x")) { Write-Host "XML после загрузки переписан платформой: $x" }
}
Write-Host "отличия от рабочей базы: $($diff.Count) файлов`n  $($diff -join "`n  ")"
if ($unexpected.Count -or $missing.Count -or $wrong.Count) {
    throw "сверка не прошла. Лишние отличия: $($unexpected -join ', '); не загружены: $($missing -join ', '); текст не совпал: $($wrong -join ', ')"
}
Write-Host 'сверка: отличаются только доработанные модули, текст совпадает'

# --- 5. Проверка модулей
function Prepare-Check([string]$from, [string]$to) {
    Mirror $from $to
    $g = "$to\CommonModules\ИнтеграцияЕГАИСУТКлиентСерверГлобальный\Ext\Module.bsl"
    $t = [IO.File]::ReadAllText($g, $utf8)
    $t = [regex]::Replace($t, '(?m)^(Функция|Процедура) (\w+)\(', '$1 ТестПроверки_$2(')
    [IO.File]::WriteAllText($g, $t, $utf8Bom)
    $a = "$to\Ext\OrdinaryApplicationModule.bsl"
    $t = [IO.File]::ReadAllText($a, $utf8)
    $t = [regex]::Replace($t, '(?m)^Перем НаправлениеПоиска Экспорт;', '//Перем НаправлениеПоиска Экспорт;')
    [IO.File]::WriteAllText($a, $t, $utf8Bom)
}
function Check([string]$dump, [string]$name) {
    $cib = "$Work\$name-ib"
    New-FileIb $cib
    $r = Run @('DESIGNER', '/F', "`"$cib`"", '/LoadConfigFromFiles', "`"$dump`"") "$name-load"
    if ($r.Code -ne 0) { throw "$name`: загрузка не удалась`n$($r.Out)" }
    $r = Run @('DESIGNER', '/F', "`"$cib`"", '/CheckModules', '-ThickClientOrdinaryApplication', '-Server', '-ExternalConnection') "$name-check"
    # Ошибка глобального контекста останавливает проверку на первых строках
    if (($r.Out -split "`n").Count -lt 100 -and $r.Out -match 'уже определена') { throw "$name`: проверка остановилась на глобальном контексте:`n$($r.Out)" }
    return @($r.Out -split "`n" | Where-Object { $_ -match '(Документ\.ЧекККМ|Обработка\.ТОСервер|Обработка\.ПереподключениеТорговогоОборудования|ОбщийМодуль\.УправлениеМаркетинговымиАкциями|Отчет\.УмКо_СводныйОтчет\.|Отчет\.БЛ_АнализПродажИОстатков|Документ\.ВозвратТоваровОтПокупателя|Обработка\.ДопПечатьПоЧеку)' } |
        ForEach-Object { $_.Trim() })
}
Prepare-Check $patched "$Work\chk"
$errs = Check "$Work\chk" 'chk'
if ($errs.Count) {
    # Есть ли эти ошибки и без доработок
    Prepare-Check $live "$Work\base"
    $base = Check "$Work\base" 'base'
    $strip = { param($s) $s -replace '\(\d+,\d+\)', '' }
    $baseSet = @($base | ForEach-Object { & $strip $_ })
    $new = @($errs | Where-Object { $baseSet -notcontains (& $strip $_) })
    Write-Host "ошибки в доработанных объектах: $($errs.Count), из них были и до доработок: $($errs.Count - $new.Count)"
    if ($new.Count) { throw "новые ошибки компиляции:`n$($new -join "`n")" }
} else {
    Write-Host 'ошибок в доработанных объектах нет'
}
Write-Host ("готово: {0} ({1:n0} c)" -f $Cf, $sw.Elapsed.TotalSeconds)
exit 0
