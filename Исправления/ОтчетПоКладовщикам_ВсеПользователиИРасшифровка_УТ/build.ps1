# Доработка отчета конфигурации УТ 10.3 «Отчет по кладовщикам» (Отчеты.ОтчетПоКладовщикам):
#   - параметр «Все пользователи» в настройках: ответственные ищутся среди всех пользователей,
#     в том числе уволенных (без флажка — как раньше, только папка пользователей «Склады», код SKLAD);
#   - расшифровка по документам из внешнего отчета «Отчет по кладовщикам (все пользователи)».
#
#   build.ps1 [-TestDir <каталог> [-UtBase <файловая база с конфигурацией УТ>]]
#
# Результат (в папке скрипта):
#   ОтчетПоКладовщикам_МодульФормы.bsl         — модуль формы ФормаОтчета целиком;
#   ОтчетПоКладовщикам_СхемаКомпоновкиДанных.xml — схема ОсновнаяСхемаКомпоновкиДанных целиком.
# С -TestDir собирает там же внешнюю копию отчета с этими изменениями (для проверки), с -UtBase — и .erf.
param(
    [string]$TestDir,
    [string]$UtBase,
    [string]$Platform = 'C:\Program Files (x86)\1cv8\8.3.12.1790\bin\1cv8.exe',
    [string]$DumpRoot = 'D:\002_BASE\Vibe\УТ'
)

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$Name = 'ОтчетПоКладовщикам'
$cfgRep = Join-Path $DumpRoot "Reports\$Name"
$drillSrc = Join-Path (Split-Path -Parent $here) 'ОтчетПоКладовщикам_ВсеПользователи\Расшифровка.bsl'
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$CR = "`r`n"

function Save([string]$path, [string]$text) {
    New-Item -ItemType Directory -Force (Split-Path -Parent $path) | Out-Null
    [IO.File]::WriteAllText($path, $text, $utf8Bom)
}
function Read-Text([string]$path) { [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) }
function Replace-Once([string]$text, [string]$old, [string]$new, [string]$what) {
    $i = $text.IndexOf($old, [StringComparison]::Ordinal)
    if ($i -lt 0) { throw "Не найдено: $what" }
    if ($text.IndexOf($old, $i + 1, [StringComparison]::Ordinal) -ge 0) { throw "Найдено больше одного: $what" }
    return $text.Substring(0, $i) + $new + $text.Substring($i + $old.Length)
}
function New-BoolParam([string]$name, [string]$title, [string]$restrict) {
    return @"
	<parameter>
		<name>$name</name>
		<title xsi:type="v8:LocalStringType">
			<v8:item>
				<v8:lang>ru</v8:lang>
				<v8:content>$title</v8:content>
			</v8:item>
		</title>
		<valueType>
			<v8:Type>xs:boolean</v8:Type>
		</valueType>
		<value xsi:type="xs:boolean">false</value>
		<useRestriction>$restrict</useRestriction>
	</parameter>

"@ -replace "`r?`n", "`n"
}

#region Контейнер Form.bin (файлы form и module, без сжатия)
function Read-Block([byte[]]$b, [int]$addr) {
    $ms = New-Object IO.MemoryStream
    $rest = [Convert]::ToInt32([Text.Encoding]::ASCII.GetString($b, $addr + 2, 8), 16)
    while ($true) {
        $h = [Text.Encoding]::ASCII.GetString($b, $addr, 31)
        $page = [Convert]::ToInt32($h.Substring(11, 8), 16); $next = [Convert]::ToInt32($h.Substring(20, 8), 16)
        $n = [Math]::Min($page, $rest); $ms.Write($b, $addr + 31, $n); $rest -= $n
        if ($next -eq 0x7fffffff -or $rest -le 0) { break }
        $addr = $next
    }
    return , $ms.ToArray()
}
function Read-Container([string]$path) {
    $b = [IO.File]::ReadAllBytes($path); $toc = Read-Block $b 16; $res = [ordered]@{}
    for ($i = 0; $i -lt $toc.Length; $i += 12) {
        $hdr = Read-Block $b ([BitConverter]::ToInt32($toc, $i))
        $nm = [Text.Encoding]::Unicode.GetString($hdr, 20, $hdr.Length - 20).TrimEnd([char]0)
        $res[$nm] = [pscustomobject]@{ Header = $hdr; Data = (Read-Block $b ([BitConverter]::ToInt32($toc, $i + 4))) }
    }
    return $res
}
function Write-Container([string]$path, $files) {
    $ms = New-Object IO.MemoryStream
    $w = { param([byte[]]$x) $ms.Write($x, 0, $x.Length) }
    $blk = {
        param([byte[]]$data, [int]$page)
        if ($page -lt $data.Length) { $page = $data.Length }
        & $w ([Text.Encoding]::ASCII.GetBytes(("`r`n{0:x8} {1:x8} 7fffffff `r`n" -f $data.Length, $page)))
        & $w $data
        if ($page -gt $data.Length) { & $w (New-Object byte[] ($page - $data.Length)) }
    }
    & $w ([byte[]](0xFF, 0xFF, 0xFF, 0x7F, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0))
    $tocPage = 512; $addr = 16 + 31 + $tocPage; $toc = New-Object IO.MemoryStream
    foreach ($f in $files.Values) {
        $ha = $addr; $addr += 31 + $f.Header.Length; $da = $addr; $addr += 31 + $f.Data.Length
        foreach ($v in $ha, $da, 0x7fffffff) { $x = [BitConverter]::GetBytes([int]$v); $toc.Write($x, 0, 4) }
    }
    & $blk $toc.ToArray() $tocPage
    foreach ($f in $files.Values) { & $blk $f.Header 0; & $blk $f.Data 0 }
    New-Item -ItemType Directory -Force (Split-Path -Parent $path) | Out-Null
    [IO.File]::WriteAllBytes($path, $ms.ToArray())
}
#endregion

#region Схема компоновки
$s = (Read-Text "$cfgRep\Templates\ОсновнаяСхемаКомпоновкиДанных\Ext\Template.xml").TrimStart([char]0xFEFF) -replace "`r?`n", "`n"

# Запрос набора — целиком из ОтчетПоКладовщикам_ЗапросСКД.txt:
#   принятые — только по приходным ордерам (ответственный ордера); собранные — как раньше;
#   флажок «Все пользователи» (параметр ВсеПользователи) — все ответственные, без него — папка «Склады»;
#   движения без ответственного — всегда, строкой с пустым ответственным;
#   поле «Документ» (регистратор) — только при параметре ПоДокументам (отчет-расшифровка).
$q = (Read-Text (Join-Path $here "$($Name)_ЗапросСКД.txt")).TrimStart([char]0xFEFF) -replace "`r?`n", "`n"
$q = [Security.SecurityElement]::Escape($q.TrimEnd())
$qi = $s.IndexOf("<query>"); $qe = $s.IndexOf("</query>")
if ($qi -lt 0 -or $qe -lt $qi -or $s.IndexOf("<query>", $qi + 1) -ge 0) { throw 'запрос набора не найден или их несколько' }
$s = $s.Substring(0, $qi + 7) + $q + $s.Substring($qe)
$docField = @"
		<field xsi:type="DataSetFieldField">
			<dataPath>Документ</dataPath>
			<field>Документ</field>
			<title xsi:type="v8:LocalStringType">
				<v8:item>
					<v8:lang>ru</v8:lang>
					<v8:content>Документ</v8:content>
				</v8:item>
			</title>
		</field>
		<dataSource>ИсточникДанных1</dataSource>

"@ -replace "`r?`n", "`n"
$s = Replace-Once $s "`t`t<dataSource>ИсточникДанных1</dataSource>`n" $docField 'поле Документ в наборе'

# Параметры ВсеПользователи (значение — из флажка «Все пользователи» на форме) и ПоДокументам; оба служебные, в настройках не видны.
$s = Replace-Once $s "`t<settingsVariant>" ((New-BoolParam 'ВсеПользователи' 'Все пользователи' 'true') +
    (New-BoolParam 'ПоДокументам' 'По документам' 'true') + "`t<settingsVariant>") 'параметры ВсеПользователи и ПоДокументам'

# План и выполнение плана — и в строках складов (вместо детальных записей теперь группировка «Склад»).
$n = ([regex]::Matches($s, "`t`t<group>Ответственный</group>`n")).Count
if ($n -ne 2) { throw "ожидалось 2 итога по группировке Ответственный, найдено $n" }
$s = $s.Replace("`t`t<group>Ответственный</group>`n", "`t`t<group>Ответственный</group>`n`t`t<group>Склад</group>`n")

$schema = $s -replace "`n", $CR
Save (Join-Path $here "$($Name)_СхемаКомпоновкиДанных.xml") $schema
#endregion

#region Модуль формы и событие расшифровки
$c = Read-Container "$cfgRep\Forms\ФормаОтчета\Ext\Form.bin"
$m = $utf8Bom.GetString($c['module'].Data).TrimStart([char]0xFEFF) -replace "`r?`n", "`n"
$m = "Перем НастройкиОтчета; // настройки последнего формирования — для расшифровки`n" +
     "Перем НастройкиРасшифровки Экспорт; // заполняется, если форма открыта как расшифровка по документам`n`n" + $m.TrimStart("`n")
$m = Replace-Once $m "Процедура ПриОткрытии()`n`n" `
    ("Процедура ПриОткрытии()`n`n`tЕсли НастройкиРасшифровки <> Неопределено Тогда`n" +
     "`t`tКомпоновщикНастроек.ЗагрузитьНастройки(НастройкиРасшифровки);`n`tКонецЕсли;`n`n") 'настройки расшифровки при открытии'
$m = Replace-Once $m "`tНастройкиКомпоновкиДанных = КомпоновщикНастроек.ПолучитьНастройки();`n" `
    ("`tСхемаКомпоновкиДанных.Параметры.Найти(`"ПоДокументам`").Значение = (НастройкиРасшифровки <> Неопределено);`n`n" +
     "`tНастройкиКомпоновкиДанных = КомпоновщикНастроек.ПолучитьНастройки();`n" +
     "`tНастройкиОтчета = КомпоновщикНастроек.ПолучитьНастройки();`n" +
     "`tДобавитьОформлениеПустогоОтветственного(НастройкиКомпоновкиДанных);`n") 'запоминание настроек'
$m = Replace-Once $m "`tЕсли ПоДням Тогда`n`t`tНастроитьВыводПоДням(НастройкиКомпоновкиДанных);`n`tКонецЕсли;`n" `
    "`tЕсли ПоДням Тогда`n`t`tНастроитьВыводПоДням(НастройкиКомпоновкиДанных);`n`tИначе`n`t`tЗаменитьДетальныеЗаписиНаСклад(НастройкиКомпоновкиДанных.Структура);`n`tКонецЕсли;`n" 'группировка по складу вместо детальных записей'
$m = Replace-Once $m "`tСхемаКомпоновкиДанных.Параметры.Найти(`"ПоДням`").Значение = ПоДням;`n" `
    ("`tСхемаКомпоновкиДанных.Параметры.Найти(`"ПоДням`").Значение = ПоДням;`n" +
     "`t// Флажок «Все пользователи»: ответственные среди всех пользователей, в том числе уволенных (без него — папка «Склады»).`n" +
     "`tСхемаКомпоновкиДанных.Параметры.Найти(`"ВсеПользователи`").Значение = ВсеПользователи;`n") 'параметр ВсеПользователи из флажка'
$drill = (Read-Text $drillSrc).TrimStart([char]0xFEFF) -replace "`r?`n", "`n"
$drill = Replace-Once $drill "`tФорма.ДатаКон = ПараметрыДанных.Найти(`"ДатаКон`").Значение;`n" `
    "`tФорма.ДатаКон = ПараметрыДанных.Найти(`"ДатаКон`").Значение;`n`tФорма.ВсеПользователи = ВсеПользователи;`n" 'флажок в отчет-расшифровку'
$empty = @"
// Строка движений без ответственного (приходные ордера без ответственного и т. п.) — выводится всегда,
// подпись «<ответственный не указан>» вместо пустой ячейки.
Процедура ДобавитьОформлениеПустогоОтветственного(Настройки)

	ЭлементОформления = Настройки.УсловноеОформление.Элементы.Добавить();
	ЭлементОформления.Использование = Истина;

	ОформляемоеПоле = ЭлементОформления.Поля.Элементы.Добавить();
	ОформляемоеПоле.Поле = Новый ПолеКомпоновкиДанных("Ответственный");
	ОформляемоеПоле.Использование = Истина;

	ЭлементОтбора = ЭлементОформления.Отбор.Элементы.Добавить(Тип("ЭлементОтбораКомпоновкиДанных"));
	ЭлементОтбора.ЛевоеЗначение = Новый ПолеКомпоновкиДанных("Ответственный");
	ЭлементОтбора.ВидСравнения = ВидСравненияКомпоновкиДанных.Равно;
	ЭлементОтбора.ПравоеЗначение = Справочники.Пользователи.ПустаяСсылка();
	ЭлементОтбора.Использование = Истина;

	ЭлементОформления.Оформление.УстановитьЗначениеПараметра("Текст", "<ответственный не указан>");

КонецПроцедуры
"@ -replace "`r?`n", "`n"
$m = $m.TrimEnd() + "`n`n" + $drill.Trim() + "`n`n" + $empty.Trim() + "`n"
Save (Join-Path $here "$($Name)_МодульФормы.bsl") ($m -replace "`n", $CR)
#endregion

Write-Host "Готово: $($Name)_МодульФормы.bsl, $($Name)_СхемаКомпоновкиДанных.xml"
if (-not $TestDir) { return }

#region Внешняя копия для проверки (те же схема, модуль и событие ОбработкаРасшифровки поля Результат)
function Get-Uuid([string]$x) {
    $h = [Security.Cryptography.MD5]::Create().ComputeHash([Text.Encoding]::UTF8.GetBytes("BL-ut-storekeepers-cfg-test:" + $x))
    return ([guid]::new($h)).ToString()
}
$TName = 'ОтчетПоКладовщикамТест'
if (Test-Path $TestDir) { Remove-Item $TestDir -Recurse -Force }
$dst = Join-Path $TestDir $TName
$U = @{ Report = Get-Uuid 'report'; ObjType = Get-Uuid 'obj-type'; ObjValue = Get-Uuid 'obj-value'; ContObj = Get-Uuid 'contained'; Form = Get-Uuid 'form'; Template = Get-Uuid 'template' }
$cfgXml = Read-Text "$cfgRep.xml"
$ns = [regex]::Match($cfgXml, '<MetaDataObject [^>]*>').Value
Save "$TestDir\$TName.xml" (@"
<?xml version="1.0" encoding="UTF-8"?>
$ns
	<ExternalReport uuid="$($U.Report)">
		<InternalInfo>
			<xr:ContainedObject>
				<xr:ClassId>e41aff26-25cf-4bb6-b6c1-3f478a75f374</xr:ClassId>
				<xr:ObjectId>$($U.ContObj)</xr:ObjectId>
			</xr:ContainedObject>
			<xr:GeneratedType name="ExternalReportObject.$TName" category="Object">
				<xr:TypeId>$($U.ObjType)</xr:TypeId>
				<xr:ValueId>$($U.ObjValue)</xr:ValueId>
			</xr:GeneratedType>
		</InternalInfo>
		<Properties>
			<Name>$TName</Name>
			<Synonym>
				<v8:item>
					<v8:lang>ru</v8:lang>
					<v8:content>Отчет по кладовщикам (проверка доработки)</v8:content>
				</v8:item>
			</Synonym>
			<Comment/>
			<DefaultForm>ExternalReport.$TName.Form.ФормаОтчета</DefaultForm>
			<AuxiliaryForm/>
			<MainDataCompositionSchema>ExternalReport.$TName.Template.ОсновнаяСхемаКомпоновкиДанных</MainDataCompositionSchema>
			<DefaultSettingsForm/>
			<AuxiliarySettingsForm/>
			<DefaultVariantForm/>
			<VariantsStorage/>
			<SettingsStorage/>
		</Properties>
		<ChildObjects>
			<Form>ФормаОтчета</Form>
			<Template>ОсновнаяСхемаКомпоновкиДанных</Template>
		</ChildObjects>
	</ExternalReport>
</MetaDataObject>
"@ -replace "`r?`n", $CR)
Save "$dst\Forms\ФормаОтчета.xml" ([regex]::Replace((Read-Text "$cfgRep\Forms\ФормаОтчета.xml"), '<Form uuid="[^"]+">', "<Form uuid=`"$($U.Form)`">"))
Save "$dst\Templates\ОсновнаяСхемаКомпоновкиДанных.xml" ([regex]::Replace((Read-Text "$cfgRep\Templates\ОсновнаяСхемаКомпоновкиДанных.xml"), '<Template uuid="[^"]+">', "<Template uuid=`"$($U.Template)`">"))
Save "$dst\Templates\ОсновнаяСхемаКомпоновкиДанных\Ext\Template.xml" $schema

$f = $utf8Bom.GetString($c['form'].Data).TrimStart([char]0xFEFF) -replace "`r?`n", "`n"
$cfgType = ([xml]$cfgXml).MetaDataObject.Report.InternalInfo.GeneratedType | Where-Object { $_.category -eq 'Object' } | ForEach-Object { $_.TypeId }
$f = Replace-Once $f "{`"#`",$cfgType}" "{`"#`",$($U.ObjType)}" 'тип основного реквизита ОтчетОбъект'

# Реквизит ВсеПользователи (Булево) и флажок «Все пользователи» справа от «По дням» (копия флажка ПоДням: элемент 14, реквизит 12).
$i0 = $f.IndexOf("{35af3d93-d7c7-4a2e-a8eb-bac87a1a3f26,13,`n"); $end = "{14,`"ПоДням`",4294967295,0,0,0},`n{0}`n}"
$i1 = $f.IndexOf($end, $i0); if ($i0 -lt 0 -or $i1 -lt 0) { throw 'не найден флажок ПоДням' }
$cb = $f.Substring($i0, $i1 + $end.Length - $i0)
$cb = Replace-Once $cb "{35af3d93-d7c7-4a2e-a8eb-bac87a1a3f26,13,`n" "{35af3d93-d7c7-4a2e-a8eb-bac87a1a3f26,14,`n" 'id флажка'
$cb = Replace-Once $cb "{`"ru`",`"По дням`"}" "{`"ru`",`"Все пользователи`"}" 'заголовок флажка'
$cb = Replace-Once $cb "{8,336,32,426,52,1," "{8,436,32,556,52,1," 'положение флажка'
$cb = Replace-Once $cb "{2,13,0,20}" "{2,14,0,20}" 'привязка флажка 1'
$cb = Replace-Once $cb "{2,13,2,90}" "{2,14,2,120}" 'привязка флажка 2'
$cb = Replace-Once $cb "{0,13,1},0,1,`n{0,13,3}" "{0,14,1},0,1,`n{0,14,3}" 'привязка флажка 3'
$cb = Replace-Once $cb "{14,`"ПоДням`"," "{14,`"ВсеПользователи`"," 'имя флажка'
$f = $f.Substring(0, $i1 + $end.Length) + ",`n" + $cb + $f.Substring($i1 + $end.Length)
$f = Replace-Once $f "{8,`n{236a17b3-7f44-46d9-a907-75f9cdc61ab5,1," "{9,`n{236a17b3-7f44-46d9-a907-75f9cdc61ab5,1," 'число элементов формы'
$f = Replace-Once $f "{`n{1},12,`n{4," "{`n{1},13,`n{5," 'список реквизитов формы'
$attr = "{`n{11},1,0,1,`"ПоДням`",`n{`"Pattern`",`n{`"B`"}`n}`n}"
$f = Replace-Once $f $attr ($attr + ",`n{`n{12},1,0,1,`"ВсеПользователи`",`n{`"Pattern`",`n{`"B`"}`n}`n}") 'реквизит ВсеПользователи'
$f = Replace-Once $f "{3,`n{7,`n{1,`n{7}`n}`n},`n{9,`n{1,`n{8}`n}`n},`n{13,`n{1,`n{11}`n}`n}" `
    "{4,`n{7,`n{1,`n{7}`n}`n},`n{9,`n{1,`n{8}`n}`n},`n{13,`n{1,`n{11}`n}`n},`n{14,`n{1,`n{12}`n}`n}" 'привязка флажка к реквизиту'
# Форма шире на 84: 516 -> 600 (поле результата и командная панель привязаны к правому краю).
$f = Replace-Once $f "{2,508,1,1,3,0,0,8,0}" "{2,592,1,1,3,0,0,8,0}" 'направляющая правого края'
$f = Replace-Once $f "{18,8,58,508,263," "{18,8,58,592,263," 'поле Результат (1)'
$f = Replace-Once $f "{8,8,58,508,263,1," "{8,8,58,592,263,1," 'поле Результат (2)'
$f = Replace-Once $f "{8,0,0,516,25,1," "{8,0,0,600,25,1," 'командная панель'
$f = Replace-Once $f "},516,271,1,0,1,4,4,50,516,271,96}" "},600,271,1,0,1,4,4,50,600,271,96}" 'размер формы'
$evt = @"
{1,
{1,e1692cc2-605b-4535-84dd-28440238746c,
{3,"РезультатОбработкаРасшифровки",
{1,"РезультатОбработкаРасшифровки",
{1,1,
{"ru","Результат обработка расшифровки"}
},
{1,1,
{"ru","Результат обработка расшифровки"}
},
{1,1,
{"ru","Результат обработка расшифровки"}
},
{4,0,
{0},"",-1,-1,1,0,""},
{0,0,0}
}
}
}
},1,0,1,0,0,1,0,1,1,0,0,0,0,1,1},
"@ -replace "`r?`n", "`n"
$f = Replace-Once $f "`n{0},1,0,1,0,0,1,0,1,1,0,0,0,0,1,1},`n" ("`n" + $evt + "`n") 'событие ОбработкаРасшифровки поля Результат'
$c['form'].Data = [byte[]]($utf8Bom.GetPreamble() + [Text.Encoding]::UTF8.GetBytes(($f -replace "`n", $CR)))
$c['module'].Data = [byte[]]($utf8Bom.GetPreamble() + [Text.Encoding]::UTF8.GetBytes(($m -replace "`n", $CR)))
Write-Container "$dst\Forms\ФормаОтчета\Ext\Form.bin" $c
Write-Host "Внешняя копия: $TestDir"

if (-not $UtBase) { return }
$erf = Join-Path $TestDir "$TName.erf"
$log = Join-Path $TestDir 'build.log'
$p = Start-Process $Platform -ArgumentList "DESIGNER /F `"$UtBase`" /DisableStartupDialogs /DisableStartupMessages /LoadExternalDataProcessorOrReportFromFiles `"$TestDir\$TName.xml`" `"$erf`" /Out `"$log`"" -PassThru -Wait
if ($p.ExitCode -ne 0 -or -not (Test-Path $erf)) { throw "не удалось собрать .erf: $((Get-Content $log -Encoding Default) -join ' ')" }
Write-Host "готово: $erf"
#endregion
