# Собирает внешний отчёт «Непринятые перемещения» (УТ 10.3) с обычной формой.
# Форма берётся из Отчеты.ОтчетПоКладовщикам (кнопка «Сформировать», период, поле результата),
# флажок «По дням» заменяется полем «Склад», которое переносится из формы Обработки.ТоварныйОтчетТОРГ29.
#
#   build.ps1 [-UtBase <файловая база с конфигурацией УТ>]
# Без -UtBase только генерирует src. .erf собирается в базе с конфигурацией УТ: иначе реквизит формы
# «Склад» (СправочникСсылка.Склады) превратится в строку.
param(
    [string]$UtBase,
    [string]$Platform = 'C:\Program Files (x86)\1cv8\8.3.12.1790\bin\1cv8.exe',
    [string]$DumpRoot = 'D:\002_BASE\Vibe\УТ'
)

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
. (Join-Path $here 'container.ps1')
$Name = 'НепринятыеПеремещения'
$src = Join-Path $here 'src'
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$CR = "`r`n"
$ExtObjType = 'cd7b020b-1e71-4fb6-8ce1-0c7452c69a47'   # ExternalReportObject.НепринятыеПеремещения
$SkladType = '6896b257-d719-4862-b17d-45711cc3c5d0'    # СправочникСсылка.Склады
$FormUuid = '5f0e2c1a-8b7d-4e36-9a41-3c2d1e0f9b77'

function Read-Text([string]$path) { [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) }
function Save([string]$path, [string]$text) {
    New-Item -ItemType Directory -Force (Split-Path -Parent $path) | Out-Null
    [IO.File]::WriteAllText($path, $text, $utf8Bom)
}
function Replace-Once([string]$text, [string]$old, [string]$new, [string]$what) {
    $i = $text.IndexOf($old, [StringComparison]::Ordinal)
    if ($i -lt 0) { throw "Не найдено: $what" }
    if ($text.IndexOf($old, $i + 1, [StringComparison]::Ordinal) -ge 0) { throw "Найдено больше одного: $what" }
    return $text.Substring(0, $i) + $new + $text.Substring($i + $old.Length)
}
# Блок элемента формы: от "{<класс>,<id>," до его "{14,"<Имя>",...},\n{0}\n}"
function Get-Element([string]$f, [string]$head, [string]$name) {
    $i = $f.IndexOf($head, [StringComparison]::Ordinal); if ($i -lt 0) { throw "Нет элемента $name" }
    $tail = "{14,`"$name`","; $j = $f.IndexOf($tail, $i, [StringComparison]::Ordinal); if ($j -lt 0) { throw "Нет конца $name" }
    $k = $f.IndexOf("{0}`n}", $j, [StringComparison]::Ordinal) + 5
    return $f.Substring($i, $k - $i)
}

#region Форма
$c = Read-Container "$DumpRoot\Reports\ОтчетПоКладовщикам\Forms\ФормаОтчета\Ext\Form.bin"
$f = $utf8Bom.GetString($c['form'].Data).TrimStart([char]0xFEFF) -replace "`r?`n", "`n"
$t29 = Read-Container "$DumpRoot\Reports\ТоварныйОтчетТОРГ29\Forms\Форма\Ext\Form.bin"
$f29 = $utf8Bom.GetString($t29['form'].Data).TrimStart([char]0xFEFF) -replace "`r?`n", "`n"
$cfgType = ([xml](Read-Text "$DumpRoot\Reports\ОтчетПоКладовщикам.xml")).MetaDataObject.Report.InternalInfo.GeneratedType |
    Where-Object { $_.category -eq 'Object' } | ForEach-Object { $_.TypeId }

$f = Replace-Once $f '{"ru","Отчет по кладовщикам"}' '{"ru","Непринятые перемещения (без приходного ордера)"}' 'заголовок'

# Командная панель: убрать «План кладовщиков» и разделитель перед ней
$f = Replace-Once $f "{5,4e2ae925-ead1-445c-a80c-5bc6aa19f239,36,1,8," "{5,4e2ae925-ead1-445c-a80c-5bc6aa19f239,36,1,6," 'число действий'
$f = Replace-Once $f "{6,b4ed97d6-188d-494f-a7a6-3f4132bb4e38,1,abde0c9a-18a6-4e0c-bbaa-af26b911b3e6,`n{1,9d0a2e40-b978-11d4-84b6-008048da06df,0},0},`n" "" 'действие разделителя 4'
$a = $f.IndexOf("{6,c6cc27ec-7931-44f8-b7f7-561769663f16,", [StringComparison]::Ordinal)
$b = $f.IndexOf("{6,c7b44fd4-e97d-4e6a-aa36-75d41dabb19b,", [StringComparison]::Ordinal)
if ($a -lt 0 -or $b -lt $a) { throw 'действие План кладовщиков' }
$f = $f.Remove($a, $b - $a)
$f = Replace-Once $f "{5,b78f2e80-ec68-11d4-9dcf-0050bae2bc79,4,0,8," "{5,b78f2e80-ec68-11d4-9dcf-0050bae2bc79,4,0,6," 'число кнопок'
$a = $f.IndexOf(",b4ed97d6-188d-494f-a7a6-3f4132bb4e38,`n{8,`"Разделитель4`"", [StringComparison]::Ordinal)
$b = $f.IndexOf("1,4e2ae925-ead1-445c-a80c-5bc6aa19f239,36,1e2,0,0,1,0,1,0,0},", [StringComparison]::Ordinal)
if ($a -lt 0 -or $b -lt $a) { throw 'кнопки Разделитель4 / ПланКладовщиков' }
$f = $f.Remove($a, $b + "1,4e2ae925-ead1-445c-a80c-5bc6aa19f239,36,1e2,0,0,1,0,1,0,0}".Length - $a)

# Поле результата ниже: под строкой склада
$f = Replace-Once $f "{18,8,58,508,263," "{18,8,82,508,263," 'результат (1)'
$f = Replace-Once $f "{8,8,58,508,263,1," "{8,8,82,508,263,1," 'результат (2)'

# Флажок «По дням» (id 13) -> надпись «Склад:» (id 13) + поле «Склад» (id 14)
$check = Get-Element $f "{35af3d93-d7c7-4a2e-a8eb-bac87a1a3f26,13," 'ПоДням'
$label = Get-Element $f "{0fc7e20d-f241-460c-bdf4-5ad88e5474a5,3," 'НадписьДатаНач'
$label = Replace-Once $label "{0fc7e20d-f241-460c-bdf4-5ad88e5474a5,3," "{0fc7e20d-f241-460c-bdf4-5ad88e5474a5,13," 'id надписи'
$label = Replace-Once $label '{"ru","Период с:"}' '{"ru","Склад:"}' 'текст надписи'
$label = Replace-Once $label "{8,8,32,58,52,1," "{8,8,57,58,77,1," 'координаты надписи'
$label = $label.Replace("{2,3,0,20}", "{2,13,0,20}").Replace("{2,3,2,50}", "{2,13,2,50}").Replace("{0,3,1}", "{0,13,1}").Replace("{0,3,3}", "{0,13,3}")
$label = Replace-Once $label "0,0,0,0,2,2,0,0}" "0,0,0,0,7,7,0,0}" 'порядок надписи'
$label = Replace-Once $label '{14,"НадписьДатаНач",' '{14,"НадписьСклад",' 'имя надписи'

$field = Get-Element $f29 "{381ed624-9217-4e63-85db-c4c3cb87daae,17," 'Склад'
$field = Replace-Once $field "{381ed624-9217-4e63-85db-c4c3cb87daae,17," "{381ed624-9217-4e63-85db-c4c3cb87daae,14," 'id поля'
$field = Replace-Once $field '{"ru","Организация"}' '{"ru","Склад-получатель перемещений; пустой — все склады"}' 'подсказка поля'
# событие НачалоВыбора из ТОРГ-29 не нужно
$ev = [regex]::Match($field, "\{1,\n\{2,e1692cc2-605b-4535-84dd-28440238746c,\n\{3,`"СкладНачалоВыбора`"[\s\S]*?\n\}\n\}\n\}\n\}")
if (-not $ev.Success) { throw 'событие СкладНачалоВыбора' }
$field = $field.Remove($ev.Index, $ev.Length).Insert($ev.Index, "{0}")
$field = Replace-Once $field "{8,437,56,772,75,1," "{8,64,57,508,76,1," 'координаты поля'
$field = $field.Replace("{2,17,0,19}", "{2,14,0,19}").Replace("{0,17,1}", "{0,14,1}")
$field = Replace-Once $field "0,0,0,0,0,0,11,12,0,0}" "0,0,0,0,0,0,8,8,0,0}" 'порядок поля'
$f = Replace-Once $f $check ($label + ",`n" + $field) 'замена флажка'
$f = Replace-Once $f "{8,`n{236a17b3-7f44-46d9-a907-75f9cdc61ab5,1," "{9,`n{236a17b3-7f44-46d9-a907-75f9cdc61ab5,1," 'число элементов'

# Реквизиты: ПоДням -> Склад, привязка поля 14 -> реквизит 11, тип основного реквизита
$f = Replace-Once $f "{11},1,0,1,`"ПоДням`",`n{`"Pattern`",`n{`"B`"}" "{11},1,0,1,`"Склад`",`n{`"Pattern`",`n{`"#`",$SkladType}" 'реквизит Склад'
$f = Replace-Once $f "{13,`n{1,`n{11}`n}`n}" "{14,`n{1,`n{11}`n}`n}" 'привязка поля Склад'
$f = Replace-Once $f "{`"#`",$cfgType}" "{`"#`",$ExtObjType}" 'тип ОтчетОбъект'

$c['form'].Data = [byte[]]($utf8Bom.GetPreamble() + [Text.Encoding]::UTF8.GetBytes(($f -replace "`n", $CR)))
$m = (Read-Text (Join-Path $here 'МодульФормы.bsl')).TrimStart([char]0xFEFF) -replace "`r?`n", $CR
$c['module'].Data = [byte[]]($utf8Bom.GetPreamble() + [Text.Encoding]::UTF8.GetBytes($m))
Write-Container "$src\$Name\Forms\ФормаОтчета\Ext\Form.bin" $c

$fx = Read-Text "$DumpRoot\Reports\ОтчетПоКладовщикам\Forms\ФормаОтчета.xml"
Save "$src\$Name\Forms\ФормаОтчета.xml" ([regex]::Replace($fx, '<Form uuid="[^"]+">', "<Form uuid=`"$FormUuid`">"))

$root = Read-Text "$src\$Name.xml"
if ($root -notmatch '<Form>ФормаОтчета</Form>') {
    $root = Replace-Once $root '<DefaultForm/>' "<DefaultForm>ExternalReport.$Name.Form.ФормаОтчета</DefaultForm>" 'основная форма'
    $root = Replace-Once $root '<ChildObjects>' "<ChildObjects>$CR`t`t`t<Form>ФормаОтчета</Form>" 'форма в составе'
    Save "$src\$Name.xml" $root
}
#endregion

Write-Host "Исходники: $src"
if (-not $UtBase) { return }

$erf = Join-Path $here "${Name}_УТ.erf"
$log = Join-Path $env:TEMP 'bl-build-neprinyatye.log'
Remove-Item $log, $erf -ErrorAction SilentlyContinue
$p = Start-Process $Platform -ArgumentList "DESIGNER /F `"$UtBase`" /DisableStartupDialogs /DisableStartupMessages /LoadExternalDataProcessorOrReportFromFiles `"$src\$Name.xml`" `"$erf`" /Out `"$log`"" -PassThru -Wait
$out = if (Test-Path $log) { (Get-Content $log -Encoding Default) -join "`n" } else { '' }
Write-Host "сборка -> $($p.ExitCode) $out"
if ($p.ExitCode -ne 0 -or -not (Test-Path $erf)) { throw 'не удалось собрать .erf' }
Write-Host "готово: $erf"
