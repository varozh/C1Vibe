# Накладывает доработку АРМ кладовщика (опт бижутерии, пересчёт цен только нужных строк) на XML-выгрузку УТ:
# модуль формы DataProcessors\АРМКладовщикаНовый_\Forms\Форма (внутри Form.bin).
#  - добавляет ОкруглитьОптВверхДо10, ЕстьДействующаяФормулаЦен, РасчитатьПоФормуламСтрок
#    перед ТЧОсновнаяЗакупочнаяПриИзменении;
#  - заменяет ТЧОсновнаяЗакупочнаяПриИзменении, Кнопка1Нажатие, Кнопка16Нажатие.
# Заменяемые процедуры сверяются с исходной выгрузкой D:\002_BASE\Vibe\УТ: если в рабочей базе они
# изменились, скрипт останавливается. Если правка уже есть, модуль не меняется.
# Выводит список изменённых файлов (относительно DumpRoot).
#   apply.ps1 -DumpRoot <каталог выгрузки> [-OrigRoot D:\002_BASE\Vibe\УТ]
param([Parameter(Mandatory)][string]$DumpRoot, [string]$OrigRoot = 'D:\002_BASE\Vibe\УТ')
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$task = Split-Path -Parent $here
$fix  = Split-Path -Parent $task
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$utf8    = New-Object System.Text.UTF8Encoding($false)
. (Join-Path $fix 'ПромокодСуммойНаЧек\config\container.ps1')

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
# Процедура вместе с комментариями над ней
function Func-PatternC([string]$name) { '(?ms)(^//[^\n]*\n)*^(Функция|Процедура) ' + [regex]::Escape($name) + '\(.*?^Конец(Функции|Процедуры)[^\n]*' }
function Form-Module([string]$fb) { $c = Read-Container $fb; return @{ C = $c; T = $utf8.GetString($c['module'].Data).TrimStart([char]0xFEFF) } }

$rel  = 'DataProcessors\АРМКладовщикаНовый_\Forms\Форма\Ext\Form.bin'
$path = Join-Path $DumpRoot $rel
$f = Form-Module $path
$t = $f.T
if ($t -match '(?m)^Функция ОкруглитьОптВверхДо10\(') { Write-Host 'АРМКладовщикаНовый_.Форма: правка уже есть' | Out-Host; return }

$src  = Lf ([IO.File]::ReadAllText((Join-Path $task 'АРМКладовщикаНовый__Форма_МодульФормы.bsl'), $utf8).TrimStart([char]0xFEFF))
$orig = (Form-Module (Join-Path $OrigRoot $rel)).T
$nl = NlOf $t

# 1. Замена процедур (с проверкой, что в рабочей базе они такие же, как в исходной выгрузке)
foreach ($name in 'ТЧОсновнаяЗакупочнаяПриИзменении', 'Кнопка1Нажатие', 'Кнопка16Нажатие') {
    $m = One $t (Func-Pattern $name) "рабочая база: $name"
    $o = One $orig (Func-Pattern $name) "исходная выгрузка: $name"
    if ((Norm $m.Value) -ne (Norm $o.Value)) { throw "процедура $name в рабочей базе отличается от исходной выгрузки, доработку нужно сверить вручную" }
    $new = (One $src (Func-Pattern $name) "файл доработки: $name").Value
    $t = Replace-Match $t $m (Nl $new $nl)
}

# 2. Новые процедуры перед ТЧОсновнаяЗакупочнаяПриИзменении
$add = @()
foreach ($name in 'ОкруглитьОптВверхДо10', 'ЕстьДействующаяФормулаЦен', 'РасчитатьПоФормуламСтрок') {
    if ($t -match ('(?m)^(Функция|Процедура) ' + [regex]::Escape($name) + '\(')) { throw "в модуле уже есть $name" }
    $add += (One $src (Func-PatternC $name) "файл доработки: $name").Value.TrimEnd()
}
$block = "// Claude 01.12.2026: АРМ кладовщика - опт бижутерии, пересчёт цен по формулам только нужных строк`n" + ($add -join "`n`n") + "`n`n"
$p = One $t '(?m)^Процедура ТЧОсновнаяЗакупочнаяПриИзменении\(' 'начало ТЧОсновнаяЗакупочнаяПриИзменении'
$t = $t.Insert($p.Index, (Nl $block $nl))

$f.C['module'].Data = $utf8Bom.GetPreamble() + $utf8.GetBytes($t)
Write-Container $path $f.C
Write-Host 'АРМКладовщикаНовый_.Форма: правка внесена' | Out-Host
$rel
