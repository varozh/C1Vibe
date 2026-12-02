# Накладывает на XML-выгрузку Розницы доработки по возвратам (01.12.2026):
#  1. ..\ЧекККМ_ВозвратПоКарте_ДоговорЧекаПродажи (форма ЧекККМ.ФормаОплатЧека) и исправление журнала
#     эквайринга ..\Эквайринг_ПереподключениеИКонтрольПовторов (ТОСервер) - скриптом ..\ЧекККМ_ВозвратПоКарте_ДоговорЧекаПродажи\config\apply.ps1;
#  2. ..\ВозвратОтПокупателя_ПродавецИзЧека_Розница - модуль объекта и форма ВозвратТоваровОтПокупателя
#     (как в ..\Сборка_Розница_30.11_3задачи\apply-all.ps1, раздел 2);
#  3. ..\ВозвратОтПокупателя_Срок15Дней_Розница - форма ВозвратТоваровОтПокупателя.ФормаДокумента и
#     форма ДопПечатьПоЧеку.ФормаПечатиЗаявления: блоки «Баранников Антон 21.08.2026».
# Уже внесённые правки пропускаются. Выводит список изменённых файлов (относительно DumpRoot).
#   apply-all.ps1 -DumpRoot <каталог выгрузки> [-OrigRoot D:\002_BASE\Vibe\Розница]
param([Parameter(Mandatory)][string]$DumpRoot, [string]$OrigRoot = 'D:\002_BASE\Vibe\Розница')
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$fix  = Split-Path -Parent $here
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$utf8    = New-Object System.Text.UTF8Encoding($false)
$changed = New-Object System.Collections.Generic.List[string]
function Add-Changed([string]$rel) { if (-not $changed.Contains($rel)) { $changed.Add($rel) } }
. (Join-Path $fix 'ПромокодСуммойНаЧек\config\container.ps1')

function Read-Text([string]$p) { [IO.File]::ReadAllText($p, $utf8).TrimStart([char]0xFEFF) }
function Lf([string]$s) { $s.Replace("`r`n", "`n") }
function Nl([string]$s, [string]$nl) { (Lf $s).Replace("`n", $nl) }
function NlOf([string]$t) { if ($t.Contains("`r`n")) { "`r`n" } else { "`n" } }
function Norm([string]$s) { ((Lf $s) -split "`n" | ForEach-Object { $_.TrimEnd() }) -join "`n" }
function One([string]$text, [string]$pattern, [string]$what) {
    $m = [regex]::Matches($text, $pattern)
    if ($m.Count -ne 1) { throw "$what`: найдено совпадений $($m.Count) вместо 1" }
    return $m[0]
}
function Replace-Match([string]$text, $m, [string]$new) { $text.Substring(0, $m.Index) + $new + $text.Substring($m.Index + $m.Length) }
function Func-Pattern([string]$name) { '(?ms)^(Функция|Процедура) ' + [regex]::Escape($name) + '\(.*?^Конец(Функции|Процедуры)[^\r\n]*' }
function Get-FormModule([string]$fb) { $c = Read-Container $fb; return @{ C = $c; T = $utf8.GetString($c['module'].Data).TrimStart([char]0xFEFF) } }
function Set-FormModule($f, [string]$fb, [string]$text) {
    $f.C['module'].Data = $utf8Bom.GetPreamble() + $utf8.GetBytes($text)
    Write-Container $fb $f.C
}
function Get-Module([string]$path) { if ($path -like '*.bin') { (Get-FormModule $path).T } else { Read-Text $path } }
function Replace-Proc([string]$t, [string]$name, [string]$new, [string]$origText, [string]$what) {
    $m = One $t (Func-Pattern $name) "$what`: $name"
    $o = One $origText (Func-Pattern $name) "$what`: $name в исходной выгрузке"
    if ((Norm $m.Value) -ne (Norm $o.Value)) { throw "$what`: процедура $name в рабочей базе отличается от исходной, доработку нужно сверить вручную" }
    return Replace-Match $t $m (Nl $new (NlOf $t))
}
$blockRe = '(?ms)^\t// Баранников Антон 21\.08\.2026 Начало\n.*?^\t// Баранников Антон 21\.08\.2026 Конец'
# В процедуре $name заменяет блок «Баранников Антон 21.08.2026» на $new
function Replace-Block([string]$t, [string]$name, [string]$new, [string]$what) {
    $p = One $t (Func-Pattern $name) "$what`: $name"
    $b = One $p.Value ($blockRe.Replace('\n', '\r?\n')) "$what`: блок «Баранников Антон 21.08.2026» в $name"
    $proc = Replace-Match $p.Value $b (Nl $new (NlOf $t))
    return Replace-Match $t $p $proc
}

# ============================================================================
# 1. Возврат на карту + журнал эквайринга
# ============================================================================
foreach ($f in @(& (Join-Path $fix 'ЧекККМ_ВозвратПоКарте_ДоговорЧекаПродажи\config\apply.ps1') -DumpRoot $DumpRoot)) { Add-Changed $f }

# ============================================================================
# 2. Возврат от покупателя: продавец из чека
# ============================================================================
$task = Join-Path $fix 'ВозвратОтПокупателя_ПродавецИзЧека_Розница'
$mark = 'Продавец из чека 30.11.2026'

$src = Lf (Read-Text (Join-Path $task 'ВозвратТоваровОтПокупателя_МодульОбъекта.bsl'))
$newProc = (One $src '(?ms)^// Продавец из чека 30\.11\.2026: в строках.*?^КонецПроцедуры[^\n]*' 'файл модуля объекта: ЗаполнитьПродавцовИзЧековККМ').Value
$rel = 'Documents\ВозвратТоваровОтПокупателя\Ext\ObjectModule.bsl'
$path = Join-Path $DumpRoot $rel
$t = Read-Text $path
if ($t.Contains($mark)) { Write-Host 'ВозвратТоваровОтПокупателя (объект): правка уже есть' } else {
    $nl = NlOf $t
    $orig = Read-Text (Join-Path $OrigRoot $rel)
    $p = One $t (Func-Pattern 'ПередЗаписью') 'Возврат (объект): ПередЗаписью'
    $o = One $orig (Func-Pattern 'ПередЗаписью') 'Возврат (объект): ПередЗаписью в исходной выгрузке'
    if ((Norm $p.Value) -ne (Norm $o.Value)) { throw 'Возврат (объект): ПередЗаписью в рабочей базе отличается от исходной' }
    $m = One $p.Value '(?m)^\t// УмКо ниже\r?\n\tУмКо_ЗаполнитьКодыМаркировкиНаОснованииЧекаККМ\(\);' 'Возврат (объект): вызов УмКо в ПередЗаписью'
    $proc = $p.Value.Insert($m.Index, (Nl "`t// Продавец из чека 30.11.2026`n`tЗаполнитьПродавцовИзЧековККМ();`n" $nl))
    $t = Replace-Match $t $p $proc
    $p = One $t '(?m)^Процедура ПередЗаписью\(' 'Возврат (объект): начало ПередЗаписью'
    $t = $t.Insert($p.Index, (Nl "$newProc`n`n" $nl))
    [IO.File]::WriteAllText($path, $t, $utf8Bom); Add-Changed $rel
    Write-Host 'ВозвратТоваровОтПокупателя (объект): правка внесена'
}

$src = Lf (Read-Text (Join-Path $task 'ВозвратТоваровОтПокупателя_ФормаДокумента_МодульФормы.bsl'))
$newProc = (One $src (Func-Pattern 'ОбработатьСчитываниеИнформационнойКарты') 'файл модуля формы: ОбработатьСчитываниеИнформационнойКарты').Value
$relForm = 'Documents\ВозвратТоваровОтПокупателя\Forms\ФормаДокумента\Ext\Form.bin'
$fb = Join-Path $DumpRoot $relForm
$f = Get-FormModule $fb
if ($f.T.Contains($mark)) { Write-Host 'ВозвратТоваровОтПокупателя (форма, продавец): правка уже есть' } else {
    $t = Replace-Proc $f.T 'ОбработатьСчитываниеИнформационнойКарты' $newProc (Get-Module (Join-Path $OrigRoot $relForm)) 'Возврат (форма)'
    Set-FormModule $f $fb $t; Add-Changed $relForm
    Write-Host 'ВозвратТоваровОтПокупателя (форма, продавец): правка внесена'
}

# ============================================================================
# 3. Срок возврата 15 дней
# ============================================================================
$task = Join-Path $fix 'ВозвратОтПокупателя_Срок15Дней_Розница'
$mark = 'Срок возврата 15 дней 30.11.2026'

$src = Lf (Read-Text (Join-Path $task 'ВозвратТоваровОтПокупателя_ФормаДокумента_МодульФормы.bsl'))
$blocks = [regex]::Matches($src, $blockRe)
if ($blocks.Count -ne 2) { throw "файл формы возврата: блоков $($blocks.Count) вместо 2" }
$f = Get-FormModule $fb
if ($f.T.Contains($mark)) { Write-Host 'ВозвратТоваровОтПокупателя (форма, срок): правка уже есть' } else {
    $t = Replace-Block $f.T 'ПолучитьСписокДокументовСодержащихНоменклатуру' $blocks[0].Value 'Возврат (форма, срок)'
    $t = Replace-Block $t 'ТоварыЧекККМНачалоВыбора' $blocks[1].Value 'Возврат (форма, срок)'
    Set-FormModule $f $fb $t; Add-Changed $relForm
    Write-Host 'ВозвратТоваровОтПокупателя (форма, срок): правка внесена'
}

$src = Lf (Read-Text (Join-Path $task 'ДопПечатьПоЧеку_ФормаПечатиЗаявления_МодульФормы.bsl'))
$block = (One $src $blockRe 'файл ДопПечатьПоЧеку: блок').Value
$rel = 'DataProcessors\ДопПечатьПоЧеку\Forms\ФормаПечатиЗаявления\Ext\Form.bin'
$fb2 = Join-Path $DumpRoot $rel
$f = Get-FormModule $fb2
if ($f.T.Contains($mark)) { Write-Host 'ДопПечатьПоЧеку: правка уже есть' } else {
    $t = Replace-Block $f.T 'ОсновныеДействияФормыЗаявлениеНаВозврат' $block 'ДопПечатьПоЧеку'
    Set-FormModule $f $fb2 $t; Add-Changed $rel
    Write-Host 'ДопПечатьПоЧеку: правка внесена'
}

# ============================================================================
# 4. Магазин ОФИС: код маркировки без проверки в Честном знаке
# ============================================================================
$mark = 'Магазин ОФИС без кассы и ПИоТ 01.12.2026'
$rel = 'Documents\ЧекККМ\Forms\ФормаРегистрацииПродаж\Ext\Form.bin'
$fb3 = Join-Path $DumpRoot $rel
$f = Get-FormModule $fb3
if ($f.T.Contains($mark)) { Write-Host 'ЧекККМ.ФормаРегистрацииПродаж: правка уже есть' } else {
    $nl = NlOf $f.T
    $m = One $f.T '(?m)(?<=// УмКо выше \(03\.10\.2025\)\r?\n)(\t+)Если РезультатОбработкиШтрихкода\.ДанныеРазбора <> Неопределено Тогда[ \t]*' 'ЧекККМ.ФормаРегистрацииПродаж: условие разрешительного режима'
    $ind = $m.Groups[1].Value
    $new = "$ind// $mark`: код маркировки без проверки в Честном знаке$nl" +
           "$($ind)Если РезультатОбработкиШтрихкода.ДанныеРазбора <> Неопределено$nl" +
           "$ind`tИ Магазин.Код <> `"ЦБР000144`" Тогда"
    $t = Replace-Match $f.T $m $new
    Set-FormModule $f $fb3 $t; Add-Changed $rel
    Write-Host 'ЧекККМ.ФормаРегистрацииПродаж: правка внесена'
}

return $changed
