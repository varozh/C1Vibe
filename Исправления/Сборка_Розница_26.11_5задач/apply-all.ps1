# Накладывает на XML-выгрузку Розницы доработки пяти задач от 26.11.2026 (и эквайринг ВТБ):
#  1. ..\ПромокодСуммойНаЧек (промокод + бонусы) и ..\Эквайринг_ПереподключениеИКонтрольПовторов —
#     скриптом ..\ПромокодСуммойНаЧек\config\apply-to-dump.ps1;
#  2. ..\ПодарочнаяКарта_ЗапретДляКартСотрудников — формы ЧекККМ.ФормаОплатЧека, ЧекККМ.ФормаРегистрацииПродаж;
#  3. ..\ЧекККМ_ЛишниеСкидкиБонусов — форма ЧекККМ.ФормаДК (поверх правок промокода);
#  4. ..\СводныйОтчет_КПЧиСЧ_НовыеПравила_Розница — отчёт УмКо_СводныйОтчет (модуль и основная схема);
#  5. ..\АнализПродажИОстатков_РасшифровкаНоменклатуры_Розница — отчёт БЛ_АнализПродажИОстатков
#     (модуль, схема, реквизиты ПоНоменклатуре / ПоХарактеристике, форма ФормаОтчета).
# Каждая правка ищет свой якорь ровно один раз, иначе ошибка. Уже внесённая правка пропускается.
# Выводит список изменённых и новых файлов (относительно DumpRoot).
#   apply-all.ps1 -DumpRoot <каталог выгрузки>
param([Parameter(Mandatory)][string]$DumpRoot)
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$fix  = Split-Path -Parent $here
$promoCfg = Join-Path $fix 'ПромокодСуммойНаЧек\config'
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$utf8    = New-Object System.Text.UTF8Encoding($false)
$changed = New-Object System.Collections.Generic.List[string]
function Add-Changed([string]$rel) { if (-not $changed.Contains($rel)) { $changed.Add($rel) } }

function Read-Text([string]$p) { [IO.File]::ReadAllText($p, $utf8).TrimStart([char]0xFEFF) }
function Lf([string]$s) { $s.Replace("`r`n", "`n") }
function Nl([string]$s, [string]$nl) { (Lf $s).Replace("`n", $nl) }
function NlOf([string]$t) { if ($t.Contains("`r`n")) { "`r`n" } else { "`n" } }
function One([string]$text, [string]$pattern, [string]$what) {
    $m = [regex]::Matches($text, $pattern)
    if ($m.Count -ne 1) { throw "$what`: найдено совпадений $($m.Count) вместо 1" }
    return $m[0]
}
function Replace-Match([string]$text, $m, [string]$new) { $text.Substring(0, $m.Index) + $new + $text.Substring($m.Index + $m.Length) }
function Func-Pattern([string]$name) { '(?ms)^(Функция|Процедура) ' + [regex]::Escape($name) + '\(.*?^Конец(Функции|Процедуры)[^\r\n]*' }
function Section([string]$src, [int]$n) {
    $m = One $src ('(?ms)^// \(' + $n + '\) .*?^// Стало:\n(.*?)\n*(?=^/{20,}\n|\z)') "раздел ($n)"
    return $m.Groups[1].Value
}
function Patch([string]$text, [string]$pattern, [string]$new, [string]$nl, [string]$what) {
    $m = One $text $pattern $what
    return Replace-Match $text $m (Nl "$new`n" $nl)
}
function Get-FormModule([string]$fb) { $c = Read-Container $fb; return @{ C = $c; T = $utf8.GetString($c['module'].Data).TrimStart([char]0xFEFF) } }
function Set-FormModule($f, [string]$fb, [string]$text) {
    $f.C['module'].Data = $utf8Bom.GetPreamble() + $utf8.GetBytes($text)
    Write-Container $fb $f.C
}
function Same-Text([string]$a, [string]$b) { (Lf (Read-Text $a)).TrimEnd() -eq (Lf (Read-Text $b)).TrimEnd() }

. (Join-Path $promoCfg 'container.ps1')

# ============================================================================
# 1. Промокод + бонусы, эквайринг ВТБ
# ============================================================================
foreach ($f in @(& (Join-Path $promoCfg 'apply-to-dump.ps1') -DumpRoot $DumpRoot)) { Add-Changed $f }

# ============================================================================
# 2. Подарочная карта и карта сотрудника
# ============================================================================
$task = Join-Path $fix 'ПодарочнаяКарта_ЗапретДляКартСотрудников'
$mark = 'Подарочная карта и карта сотрудника 26.11.2026'

$src = Lf (Read-Text (Join-Path $task 'ЧекККМ_ФормаОплатЧека_МодульФормы.bsl'))
$block = (One $src '(?ms)^\t// Подарочная карта и карта сотрудника 26\.11\.2026 Начало\n.*?^\t// Подарочная карта и карта сотрудника 26\.11\.2026 Конец\n' 'файл ФормаОплатЧека: блок').Value
$rel = 'Documents\ЧекККМ\Forms\ФормаОплатЧека\Ext\Form.bin'
$fb = Join-Path $DumpRoot $rel
$f = Get-FormModule $fb
if ($f.T.Contains($mark)) { Write-Host 'ФормаОплатЧека: правка уже есть' } else {
    $nl = NlOf $f.T
    $p = One $f.T (Func-Pattern 'ПриОткрытии') 'ФормаОплатЧека: ПриОткрытии'
    $m = One $p.Value '(?m)^\tЗапроситьСуммуСписания = 0; //Интерсофт \+ 2024 08 15[ \t]*\r?\n\tЕсли Инт_РежимОплатыКошельком\(\) Тогда' 'ФормаОплатЧека: ЗапроситьСуммуСписания / Если Инт_РежимОплатыКошельком()'
    $t = $f.T.Insert($p.Index + $m.Index, (Nl $block $nl))
    Set-FormModule $f $fb $t; Add-Changed $rel
    Write-Host 'ФормаОплатЧека: правка внесена'
}

$src = Lf (Read-Text (Join-Path $task 'ЧекККМ_ФормаРегистрацииПродаж_МодульФормы.bsl'))
$new = (One $src (Func-Pattern 'ДействияФормыДействиеПечать') 'файл ФормаРегистрацииПродаж: ДействияФормыДействиеПечать').Value
$rel = 'Documents\ЧекККМ\Forms\ФормаРегистрацииПродаж\Ext\Form.bin'
$fb = Join-Path $DumpRoot $rel
$f = Get-FormModule $fb
$p = One $f.T (Func-Pattern 'ДействияФормыДействиеПечать') 'ФормаРегистрацииПродаж: ДействияФормыДействиеПечать'
if ($p.Value.Contains($mark)) { Write-Host 'ФормаРегистрацииПродаж (подарочная карта): правка уже есть' } else {
    # Прежний текст процедуры должен совпадать с текстом файла без вставки, иначе в базе её меняли
    $old = [regex]::Replace($new, '(?ms)^\t// Подарочная карта и карта сотрудника 26\.11\.2026 Начало\n.*?Конец\n', '')
    $norm = { param($s) ((Lf $s) -replace '[ \t]+(?=\n)', '' -replace '\n{2,}', "`n").Trim() }
    if ((& $norm $p.Value) -ne (& $norm $old)) { throw "ФормаРегистрацииПродаж: процедура ДействияФормыДействиеПечать в базе отличается от исходной`n$($p.Value)" }
    $t = Replace-Match $f.T $p (Nl $new (NlOf $f.T))
    Set-FormModule $f $fb $t; Add-Changed $rel
    Write-Host 'ФормаРегистрацииПродаж (подарочная карта): правка внесена'
}

# ============================================================================
# 3. Лишние скидки бонусов: ФормаДК
# ============================================================================
$src = Lf (Read-Text (Join-Path $fix 'ЧекККМ_ЛишниеСкидкиБонусов\ЧекККМ_ФормаДК_МодульФормы.bsl'))
$rel = 'Documents\ЧекККМ\Forms\ФормаДК\Ext\Form.bin'
$fb = Join-Path $DumpRoot $rel
$f = Get-FormModule $fb
if ($f.T.Contains('ЛС_БонусыРаспределены')) { Write-Host 'ФормаДК (лишние скидки): правка уже есть' } else {
    $t = $f.T; $nl = NlOf $t
    # (1) переменная модуля - перед первой функцией
    $m = One $t '(?m)^// 180326\r?\n// УмКо ниже\r?\nФункция ДопБонусыДоступныДляВыбора\(' 'ФормаДК (1): начало модуля'
    $t = $t.Insert($m.Index, (Nl "$(Section $src 1)`n`n" $nl))
    # (2) удаление заготовок доп. бонусов при «Основном»
    $m = One $t '(?m)^\t// Баранников Антон 14\.07\.2026 Начало\r?\n\tЕсли ПримененнаяСкидка > 0 Тогда' 'ФормаДК (2): Баранников 14.07 / ПримененнаяСкидка > 0'
    $t = $t.Insert($m.Index, (Nl "$(Section $src 2)`n`t`n" $nl))
    # (3) признак распределения
    $t = Patch $t '(?m)^\tБонусДР = Именинные;[ \t]*\r?\n' (Section $src 3) $nl 'ФормаДК (3): БонусДР = Именинные'
    # (4) ПриЗакрытии
    $m = One $t '(?ms)^// Баранников Антон 07\.09\.2026 Начало\r?\nПроцедура ПриЗакрытии\(\).*?^КонецПроцедуры[ \t]*\r?\n// Баранников Антон 07\.09\.2026 Конец' 'ФормаДК (4): ПриЗакрытии'
    $t = Replace-Match $t $m (Nl (Section $src 4) $nl)
    Set-FormModule $f $fb $t; Add-Changed $rel
    Write-Host 'ФормаДК (лишние скидки): правка внесена'
}

# ============================================================================
# 4. Сводный отчет (УмКо): модуль объекта и основная схема целиком
# ============================================================================
$task = Join-Path $fix 'СводныйОтчет_КПЧиСЧ_НовыеПравила_Розница'
$pairs = @(
    @{ Rel = 'Reports\УмКо_СводныйОтчет\Ext\ObjectModule.bsl'; New = 'config\УмКо_СводныйОтчет_МодульОбъекта.bsl'; Orig = 'src\ObjectModule_orig.bsl' },
    @{ Rel = 'Reports\УмКо_СводныйОтчет\Templates\ОсновнаяСхемаКомпоновкиДанных\Ext\Template.xml'; New = 'config\УмКо_СводныйОтчет_ОсновнаяСхемаКомпоновкиДанных.xml'; Orig = 'src\Template_orig.xml' }
)
foreach ($p in $pairs) {
    $dst = Join-Path $DumpRoot $p.Rel
    if (Same-Text $dst (Join-Path $task $p.New)) { Write-Host "$($p.Rel): правка уже есть"; continue }
    if (-not (Same-Text $dst (Join-Path $task $p.Orig))) { throw "$($p.Rel): в базе отличается от исходного $($p.Orig), файл менялся после доработки" }
    Copy-Item (Join-Path $task $p.New) $dst -Force; Add-Changed $p.Rel
    Write-Host "$($p.Rel): заменён"
}

# ============================================================================
# 5. Анализ продаж и остатков: внешний отчёт с расшифровкой -> отчёт конфигурации
# ============================================================================
$task = Join-Path $fix 'АнализПродажИОстатков_РасшифровкаНоменклатуры_Розница'
$ext  = Join-Path $task 'src\АнализПродажИОстатков'
$orig = Join-Path $fix 'АнализПродажИОстатков_Розница\src\АнализПродажИОстатков'
$rep  = 'Reports\БЛ_АнализПродажИОстатков'
$repXml = Join-Path $DumpRoot "$rep.xml"
$x = Read-Text $repXml
if ($x.Contains('<Name>ПоНоменклатуре</Name>')) { Write-Host 'БЛ_АнализПродажИОстатков: правка уже есть' } else {
    foreach ($f in 'Ext\ObjectModule.bsl', 'Templates\ОсновнаяСхемаКомпоновкиДанных\Ext\Template.xml') {
        if (-not (Same-Text (Join-Path $DumpRoot "$rep\$f") (Join-Path $orig $f))) { throw "$rep\$f`: в базе отличается от исходного внешнего отчёта" }
    }
    $extXml = Read-Text (Join-Path $task 'src\АнализПродажИОстатков.xml')
    $attrs = (One $extXml '(?ms)^\t\t\t<Attribute uuid=.*</Attribute>\r?\n' 'внешний отчёт: реквизиты').Value
    $nl = NlOf $x
    $x = Replace-Match $x (One $x '<DefaultForm/>' "$rep.xml: DefaultForm") '<DefaultForm>Report.БЛ_АнализПродажИОстатков.Form.ФормаОтчета</DefaultForm>'
    $m = One $x '(?m)^\t\t\t<Template>ОсновнаяСхемаКомпоновкиДанных</Template>' "$rep.xml: ChildObjects"
    $x = $x.Insert($m.Index, (Nl ((Lf $attrs).TrimEnd() + "`n`t`t`t<Form>ФормаОтчета</Form>`n") $nl))
    [IO.File]::WriteAllText($repXml, $x, $utf8Bom); Add-Changed "$rep.xml"

    Copy-Item (Join-Path $task 'АнализПродажИОстатков_МодульОбъекта.bsl') (Join-Path $DumpRoot "$rep\Ext\ObjectModule.bsl") -Force
    Add-Changed "$rep\Ext\ObjectModule.bsl"
    Copy-Item (Join-Path $ext 'Templates\ОсновнаяСхемаКомпоновкиДанных\Ext\Template.xml') (Join-Path $DumpRoot "$rep\Templates\ОсновнаяСхемаКомпоновкиДанных\Ext\Template.xml") -Force
    Add-Changed "$rep\Templates\ОсновнаяСхемаКомпоновкиДанных\Ext\Template.xml"

    # Форма: тип основного реквизита ВнешнийОтчетОбъект -> ОтчетОбъект.БЛ_АнализПродажИОстатков
    $extType = One $extXml 'name="ExternalReportObject\.АнализПродажИОстатков" category="Object">\s*<xr:TypeId>([0-9a-f-]{36})</xr:TypeId>' 'внешний отчёт: TypeId'
    $cfgType = One $x 'name="ReportObject\.БЛ_АнализПродажИОстатков" category="Object">\s*<xr:TypeId>([0-9a-f-]{36})</xr:TypeId>' "$rep.xml: TypeId"
    New-Item -ItemType Directory -Force (Join-Path $DumpRoot "$rep\Forms\ФормаОтчета\Ext") | Out-Null
    Copy-Item (Join-Path $ext 'Forms\ФормаОтчета.xml') (Join-Path $DumpRoot "$rep\Forms\ФормаОтчета.xml") -Force
    Add-Changed "$rep\Forms\ФормаОтчета.xml"
    $fb = Join-Path $DumpRoot "$rep\Forms\ФормаОтчета\Ext\Form.bin"
    $c = Read-Container (Join-Path $ext 'Forms\ФормаОтчета\Ext\Form.bin')
    $ft = $utf8.GetString($c['form'].Data)
    $n = ([regex]::Matches($ft, $extType.Groups[1].Value)).Count
    if ($n -ne 1) { throw "форма отчёта: TypeId внешнего отчёта найден $n раз вместо 1" }
    $c['form'].Data = $utf8.GetBytes($ft.Replace($extType.Groups[1].Value, $cfgType.Groups[1].Value))
    $mt = Lf (Read-Text (Join-Path $task 'АнализПродажИОстатков_МодульФормы.bsl'))
    $c['module'].Data = $utf8Bom.GetPreamble() + $utf8.GetBytes($mt.Replace("`n", "`r`n"))
    Write-Container $fb $c
    Add-Changed "$rep\Forms\ФормаОтчета\Ext\Form.bin"
    Write-Host 'БЛ_АнализПродажИОстатков: отчёт заменён (модуль, схема, реквизиты, форма)'
}

return $changed
