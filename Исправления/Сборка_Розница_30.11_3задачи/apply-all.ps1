# Накладывает на XML-выгрузку Розницы доработки трёх задач от 30.11.2026:
#  1. ..\СписаниеТоваров_ПроведениеРевизором_Розница — форма СписаниеТоваров.ФормаДокумента (ПриОткрытии);
#  2. ..\ВозвратОтПокупателя_ПродавецИзЧека_Розница — модуль объекта ВозвратТоваровОтПокупателя
#     (новая ЗаполнитьПродавцовИзЧековККМ + вызов в ПередЗаписью) и форма ФормаДокумента
#     (ОбработатьСчитываниеИнформационнойКарты);
#  3. ..\ЧекККМ_КонтрольОстатковПоПраву — модуль объекта ЧекККМ (ПроверитьОстаткиТоваров).
# Заменяемые процедуры сверяются с исходными из выгрузки -OrigRoot (на ней делались доработки):
# если в рабочей базе процедура уже другая, скрипт останавливается. Уже внесённая правка пропускается.
# Выводит список изменённых файлов (относительно DumpRoot).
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
# Заменяет процедуру $name в тексте $t на $new; старая должна совпасть с процедурой из исходной выгрузки
function Replace-Proc([string]$t, [string]$name, [string]$new, [string]$origText, [string]$what) {
    $m = One $t (Func-Pattern $name) "$what`: $name"
    $o = One $origText (Func-Pattern $name) "$what`: $name в исходной выгрузке"
    if ((Norm $m.Value) -ne (Norm $o.Value)) { throw "$what`: процедура $name в рабочей базе отличается от исходной, доработку нужно сверить вручную" }
    return Replace-Match $t $m (Nl $new (NlOf $t))
}

# ============================================================================
# 1. Списание товаров: ревизор проводит списание
# ============================================================================
$rel = 'Documents\СписаниеТоваров\Forms\ФормаДокумента\Ext\Form.bin'
$fb = Join-Path $DumpRoot $rel
$f = Get-FormModule $fb
if ($f.T.Contains('Списание ревизором 30.11.2026')) { Write-Host 'СписаниеТоваров: правка уже есть' } else {
    $p = One $f.T (Func-Pattern 'ПриОткрытии') 'СписаниеТоваров: ПриОткрытии'
    $m = One $p.Value '(?m)^\tЕсли РольДоступна\("РМК"\) или РольДоступна\("Менеджер"\) или РольДоступна\("Ревизор"\) Тогда[ \t]*(?=\r?$)' 'СписаниеТоваров: условие с ролью Ревизор'
    $new = "`t// Списание ревизором 30.11.2026: роль «Ревизор» убрана из условия, ревизор проводит списание." + (NlOf $f.T) + "`tЕсли РольДоступна(`"РМК`") или РольДоступна(`"Менеджер`") Тогда"
    $proc = Replace-Match $p.Value $m $new
    $t = Replace-Match $f.T $p $proc
    Set-FormModule $f $fb $t; Add-Changed $rel
    Write-Host 'СписаниеТоваров: правка внесена'
}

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
    # новая процедура - прямо перед ПередЗаписью (тот же блок #Если Клиент)
    $p = One $t '(?m)^Процедура ПередЗаписью\(' 'Возврат (объект): начало ПередЗаписью'
    $t = $t.Insert($p.Index, (Nl "$newProc`n`n" $nl))
    [IO.File]::WriteAllText($path, $t, $utf8Bom); Add-Changed $rel
    Write-Host 'ВозвратТоваровОтПокупателя (объект): правка внесена'
}

$src = Lf (Read-Text (Join-Path $task 'ВозвратТоваровОтПокупателя_ФормаДокумента_МодульФормы.bsl'))
$newProc = (One $src (Func-Pattern 'ОбработатьСчитываниеИнформационнойКарты') 'файл модуля формы: ОбработатьСчитываниеИнформационнойКарты').Value
$rel = 'Documents\ВозвратТоваровОтПокупателя\Forms\ФормаДокумента\Ext\Form.bin'
$fb = Join-Path $DumpRoot $rel
$f = Get-FormModule $fb
if ($f.T.Contains($mark)) { Write-Host 'ВозвратТоваровОтПокупателя (форма): правка уже есть' } else {
    $t = Replace-Proc $f.T 'ОбработатьСчитываниеИнформационнойКарты' $newProc (Get-Module (Join-Path $OrigRoot $rel)) 'Возврат (форма)'
    Set-FormModule $f $fb $t; Add-Changed $rel
    Write-Host 'ВозвратТоваровОтПокупателя (форма): правка внесена'
}

# ============================================================================
# 3. ЧекККМ: контроль остатков по праву пользователя
# ============================================================================
$task = Join-Path $fix 'ЧекККМ_КонтрольОстатковПоПраву'
$src = Lf (Read-Text (Join-Path $task 'ЧекККМ_МодульОбъекта.bsl'))
$newProc = (One $src (Func-Pattern 'ПроверитьОстаткиТоваров') 'файл ЧекККМ: ПроверитьОстаткиТоваров').Value
$rel = 'Documents\ЧекККМ\Ext\ObjectModule.bsl'
$path = Join-Path $DumpRoot $rel
$t = Read-Text $path
if ($t.Contains('Контроль остатков по праву 30.11.2026')) { Write-Host 'ЧекККМ: правка уже есть' } else {
    $t = Replace-Proc $t 'ПроверитьОстаткиТоваров' $newProc (Read-Text (Join-Path $task 'ЧекККМ_МодульОбъекта_orig.bsl')) 'ЧекККМ'
    [IO.File]::WriteAllText($path, $t, $utf8Bom); Add-Changed $rel
    Write-Host 'ЧекККМ: правка внесена'
}

return $changed
