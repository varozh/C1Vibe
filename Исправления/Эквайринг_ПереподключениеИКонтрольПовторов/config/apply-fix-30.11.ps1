# Накладывает исправление 30.11.2026 (..\ТОСервер_МодульОбъекта_Исправление_30.11.bsl) на XML-выгрузку:
# в модуле объекта обработки ТОСервер заменяются процедуры ЗаписатьЖурналОперацийПоКартам
# и ДобавитьОперациюПоКартеВЖурнал. Выводит список изменённых файлов (относительно DumpRoot).
#   apply-fix-30.11.ps1 -DumpRoot <каталог выгрузки>
param([Parameter(Mandatory)][string]$DumpRoot)
$ErrorActionPreference = 'Stop'
$task = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$utf8    = New-Object System.Text.UTF8Encoding($false)
function Lf([string]$s) { $s.Replace("`r`n", "`n") }
function One([string]$text, [string]$pattern, [string]$what) {
    $m = [regex]::Matches($text, $pattern)
    if ($m.Count -ne 1) { throw "$what`: найдено совпадений $($m.Count) вместо 1" }
    return $m[0]
}
function Func-Pattern([string]$name) { '(?ms)^Процедура ' + [regex]::Escape($name) + '\(.*?^КонецПроцедуры[^\r\n]*' }

$src = Lf ([IO.File]::ReadAllText((Join-Path $task 'ТОСервер_МодульОбъекта_Исправление_30.11.bsl'), $utf8).TrimStart([char]0xFEFF))
$rel = 'DataProcessors\ТОСервер\Ext\ObjectModule.bsl'
$path = Join-Path $DumpRoot $rel
$mod = [IO.File]::ReadAllText($path, $utf8).TrimStart([char]0xFEFF)
if ($mod.Contains('Эквайринг 30.11.2026')) { Write-Host 'ТОСервер: исправление уже есть'; return @() }
$nl = if ($mod.Contains("`r`n")) { "`r`n" } else { "`n" }
foreach ($p in 'ЗаписатьЖурналОперацийПоКартам', 'ДобавитьОперациюПоКартеВЖурнал') {
    $new = (One $src (Func-Pattern $p) "файл исправления: $p").Value
    $m = One $mod (Func-Pattern $p) "ТОСервер: $p"
    $mod = $mod.Substring(0, $m.Index) + $new.Replace("`n", $nl) + $mod.Substring($m.Index + $m.Length)
}
[IO.File]::WriteAllText($path, $mod, $utf8Bom)
Write-Host 'ТОСервер: исправление внесено'
return @($rel)
