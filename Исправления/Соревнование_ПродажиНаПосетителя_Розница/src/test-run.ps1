# Проверка собранного .erf на рабочей базе Розницы (только чтение): открывает отчет через COM,
# формирует основной вариант и выводит текст табличного документа. Запуск в 32-битном PowerShell.
param(
    [string]$Erf = 'D:\002_BASE\Vibe\Исправления\Соревнование_ПродажиНаПосетителя_Розница\СоревнованиеПродажиНаПосетителя.erf',
    [string]$Start = '2026-11-27',
    [string]$End = '2026-11-29',
    [int]$MinVisitors = -1,
    [string]$Out
)
$ErrorActionPreference = 'Stop'
$cfg = Get-Content 'D:\002_BASE\Vibe\mcp-retail\config.json' -Raw -Encoding UTF8 | ConvertFrom-Json
$ss = ConvertTo-SecureString ([string]$cfg.passwordEnc)
$pwd1 = [Runtime.InteropServices.Marshal]::PtrToStringBSTR([Runtime.InteropServices.Marshal]::SecureStringToBSTR($ss))
$t = [System.__ComObject]
function Get-Prop($o, $n) { , $t.InvokeMember($n, 'GetProperty', $null, $o, $null) }
function Set-Prop($o, $n, $v) { [void]$t.InvokeMember($n, 'SetProperty', $null, $o, @(, $v)) }
function Invoke-M($o, $n) { , $t.InvokeMember($n, 'InvokeMethod', $null, $o, [object[]]$args) }
$conn = New-Object -ComObject V83.COMConnector
$db = $conn.Connect(('Srvr="{0}";Ref="{1}";Usr="{2}";Pwd="{3}";' -f $cfg.server, $cfg.ref, $cfg.user, $pwd1))
function New-O { param($name) , $t.InvokeMember('NewObject', 'InvokeMethod', $null, $db, [object[]](@($name) + $args)) }

$prot = New-O 'ОписаниеЗащитыОтОпасныхДействий'
Set-Prop $prot 'ПредупреждатьОбОпасныхДействиях' $false
$rep = Invoke-M (Get-Prop $db 'ВнешниеОтчеты') 'Создать' $Erf $false $prot
$schema = Get-Prop $rep 'СхемаКомпоновкиДанных'
$st = Get-Prop (Get-Prop $rep 'КомпоновщикНастроек') 'Настройки'
$dp = Get-Prop $st 'ПараметрыДанных'
$per = New-O 'СтандартныйПериод' ([datetime]$Start) ([datetime]::Parse($End).AddDays(1).AddSeconds(-1))
[void](Invoke-M $dp 'УстановитьЗначениеПараметра' 'ПериодСоревнования' $per)
if ($MinVisitors -ge 0) { [void](Invoke-M $dp 'УстановитьЗначениеПараметра' 'МинимумПосетителей' $MinVisitors) }

$tpl = Invoke-M (New-O 'КомпоновщикМакетаКомпоновкиДанных') 'Выполнить' $schema $st
$proc = New-O 'ПроцессорКомпоновкиДанных'
[void](Invoke-M $proc 'Инициализировать' $tpl)
$doc = New-O 'ТабличныйДокумент'
$op = New-O 'ПроцессорВыводаРезультатаКомпоновкиДанныхВТабличныйДокумент'
[void](Invoke-M $op 'УстановитьДокумент' $doc)
[void](Invoke-M $op 'Вывести' $proc)

$h = [int](Get-Prop $doc 'ВысотаТаблицы'); $w = [int](Get-Prop $doc 'ШиринаТаблицы')
$lines = for ($r = 1; $r -le $h; $r++) {
    (1..$w | ForEach-Object { Get-Prop (Invoke-M $doc 'Область' ([int]$r) ([int]$_) ([int]$r) ([int]$_)) 'Текст' }) -join "`t"
}
if ($Out) { [IO.File]::WriteAllLines($Out, [string[]]$lines, (New-Object Text.UTF8Encoding($true))) } else { $lines }
