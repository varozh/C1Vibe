# Накладывает на XML-выгрузку Розницы:
#  - исправление журнала эквайринга 30.11.2026 (..\..\Эквайринг_ПереподключениеИКонтрольПовторов\config\apply-fix-30.11.ps1);
#  - возврат по карте по виду оплаты и договору чека продажи (..\ЧекККМ_ФормаОплатЧека_МодульФормы.bsl).
# Выводит список изменённых файлов (относительно DumpRoot).
#   apply.ps1 -DumpRoot <каталог выгрузки>
param([Parameter(Mandatory)][string]$DumpRoot)
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$task = Split-Path -Parent $here
$fix  = Split-Path -Parent $task
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$utf8    = New-Object System.Text.UTF8Encoding($false)
$changed = New-Object System.Collections.Generic.List[string]
function Lf([string]$s) { $s.Replace("`r`n", "`n") }
function One([string]$text, [string]$pattern, [string]$what) {
    $m = [regex]::Matches($text, $pattern)
    if ($m.Count -ne 1) { throw "$what`: найдено совпадений $($m.Count) вместо 1" }
    return $m[0]
}
. (Join-Path $fix 'ПромокодСуммойНаЧек\config\container.ps1')

foreach ($f in @(& (Join-Path $fix 'Эквайринг_ПереподключениеИКонтрольПовторов\config\apply-fix-30.11.ps1') -DumpRoot $DumpRoot)) { $changed.Add($f) }

$src = Lf ([IO.File]::ReadAllText((Join-Path $task 'ЧекККМ_ФормаОплатЧека_МодульФормы.bsl'), $utf8).TrimStart([char]0xFEFF))
# Блок из раздела (1); раздел (2) - тот же текст с другим отступом
$block = [regex]::Match($src, '(?ms)^\t+// Возврат по карте 30\.11\.2026 Начало\n\t+Если ВидОперации.*?^\t+// Возврат по карте 30\.11\.2026 Конец\n').Value
if (-not $block) { throw 'файл: вставка не найдена' }
$proc  = (One $src '(?ms)^// Возврат по карте 30\.11\.2026 Начало\n// Возврат по карте идёт.*?^// Возврат по карте 30\.11\.2026 Конец\n' 'файл: процедура').Value

$rel = 'Documents\ЧекККМ\Forms\ФормаОплатЧека\Ext\Form.bin'
$fb = Join-Path $DumpRoot $rel
$c = Read-Container $fb
$mod = $utf8.GetString($c['module'].Data).TrimStart([char]0xFEFF)
if ($mod.Contains('Процедура ВозвратПоКартеЧекаПродажи(')) { Write-Host 'ФормаОплатЧека: правка уже есть' } else {
    $nl = if ($mod.Contains("`r`n")) { "`r`n" } else { "`n" }
    $p = One $mod '(?ms)^Процедура ТипыОплатНажатие\(.*?^КонецПроцедуры' 'ФормаОплатЧека: ТипыОплатНажатие'
    $body = $p.Value
    $calls = [regex]::Matches($body, '(?m)^(\t+)ЗаполнитьТаблицуВидыОплаты\(Перечисления\.ТипыОплатЧекаККМ\.ПлатежнаяКарта\);[ \t]*\r?\n')
    if ($calls.Count -ne 2) { throw "ТипыОплатНажатие: вызовов ЗаполнитьТаблицуВидыОплаты(ПлатежнаяКарта) $($calls.Count) вместо 2" }
    # Вставляем с конца, чтобы не сбивать позиции; отступ блока - как у вызова
    $baseIndent = ([regex]::Match($block, '^\t+')).Value.Length
    for ($i = $calls.Count - 1; $i -ge 0; $i--) {
        $m = $calls[$i]
        $ind = $m.Groups[1].Value
        $ins = [regex]::Replace($block, '(?m)^\t{' + $baseIndent + '}', $ind)
        $body = $body.Insert($m.Index + $m.Length, ("$ind`n" + $ins).Replace("`n", $nl))
    }
    $mod = $mod.Substring(0, $p.Index) + $proc.Replace("`n", $nl) + $nl + $body + $mod.Substring($p.Index + $p.Length)
    $c['module'].Data = $utf8Bom.GetPreamble() + $utf8.GetBytes($mod)
    Write-Container $fb $c
    $changed.Add($rel)
    Write-Host 'ФормаОплатЧека: правка внесена'
}
return $changed
