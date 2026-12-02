# Собирает внешний отчет «Анализ продаж и остатков (цены на 5 и на 0)» с флажками
# «Расшифровка по номенклатуре» и «Расшифровка по характеристике».
#
#   build.ps1 [-Base <файловая база для сборки>]
#
# Основа — исходный внешний отчет (..\АнализПродажИОстатков_Розница\src). Изменения:
#   - реквизиты отчета ПоНоменклатуре, ПоХарактеристике (Булево);
#   - обычная форма отчета (стандартная форма отчета СКД из template\Form.bin) с двумя флажками;
#   - схема: запрос из Запрос.txt, поля Товар / ХарактеристикаТовара / ГруппаЦены, скрытые параметры
#     ДетальноПоНоменклатуре / ДетальноПоХарактеристике, в строках товаров проценты скрыты (модуль объекта);
#   - модуль объекта: АнализПродажИОстатков_МодульОбъекта.bsl, модуль формы: АнализПродажИОстатков_МодульФормы.bsl.
# Без -Base собираются только исходники в src. В отчете нет типов конфигурации, так что подходит пустая база.
param(
    [string]$Base,
    [string]$Platform = 'C:\Program Files (x86)\1cv8\8.3.12.1790\bin\1cv8.exe'
)

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
. (Join-Path $here 'container.ps1')
$Name = 'АнализПродажИОстатков'
$orig = Join-Path $here "..\АнализПродажИОстатков_Розница\src"
$src = Join-Path $here 'src'
$dst = Join-Path $src $Name
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$CR = "`r`n"

function Get-Uuid([string]$s) {
    $h = [Security.Cryptography.MD5]::Create().ComputeHash([Text.Encoding]::UTF8.GetBytes("BL-retail-sales-stock-detail:" + $s))
    return ([guid]::new($h)).ToString()
}
function Save([string]$path, [string]$text) {
    New-Item -ItemType Directory -Force (Split-Path -Parent $path) | Out-Null
    [IO.File]::WriteAllText($path, ($text -replace "`r?`n", $CR), $utf8Bom)
}
function Read-Text([string]$path) { [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8).TrimStart([char]0xFEFF) -replace "`r?`n", "`n" }
function Replace-Once([string]$text, [string]$old, [string]$new, [string]$what) {
    $i = $text.IndexOf($old, [StringComparison]::Ordinal)
    if ($i -lt 0) { throw "Не найдено: $what" }
    if ($text.IndexOf($old, $i + 1, [StringComparison]::Ordinal) -ge 0) { throw "Найдено больше одного: $what" }
    return $text.Substring(0, $i) + $new + $text.Substring($i + $old.Length)
}
function Esc([string]$s) { [Security.SecurityElement]::Escape($s) }

if (Test-Path $src) { Remove-Item $src -Recurse -Force }
Copy-Item $orig $src -Recurse

$U = @{
    Form = Get-Uuid 'form'
    AttrNom = Get-Uuid 'attr-nom'
    AttrChar = Get-Uuid 'attr-char'
}

#region Корневой XML: реквизиты и форма
$x = Read-Text "$src\$Name.xml"
$x = Replace-Once $x '<DefaultForm/>' "<DefaultForm>ExternalReport.$Name.Form.ФормаОтчета</DefaultForm>" 'основная форма'
function Attr([string]$uuid, [string]$nm, [string]$syn) {
@"
			<Attribute uuid="$uuid">
				<Properties>
					<Name>$nm</Name>
					<Synonym>
						<v8:item>
							<v8:lang>ru</v8:lang>
							<v8:content>$syn</v8:content>
						</v8:item>
					</Synonym>
					<Comment/>
					<Type>
						<v8:Type>xs:boolean</v8:Type>
					</Type>
					<PasswordMode>false</PasswordMode>
					<Format/>
					<EditFormat/>
					<ToolTip/>
					<MarkNegatives>false</MarkNegatives>
					<Mask/>
					<MultiLine>false</MultiLine>
					<ExtendedEdit>false</ExtendedEdit>
					<MinValue xsi:nil="true"/>
					<MaxValue xsi:nil="true"/>
					<FillChecking>DontCheck</FillChecking>
					<ChoiceFoldersAndItems>Items</ChoiceFoldersAndItems>
					<ChoiceParameterLinks/>
					<ChoiceParameters/>
					<QuickChoice>Auto</QuickChoice>
					<CreateOnInput>Auto</CreateOnInput>
					<ChoiceForm/>
					<LinkByType/>
					<ChoiceHistoryOnInput>Auto</ChoiceHistoryOnInput>
				</Properties>
			</Attribute>
"@ -replace "`r?`n", "`n"
}
$children = (Attr $U.AttrNom 'ПоНоменклатуре' 'Расшифровка по номенклатуре') + "`n" +
    (Attr $U.AttrChar 'ПоХарактеристике' 'Расшифровка по характеристике') + "`n" +
    "`t`t`t<Form>ФормаОтчета</Form>`n`t`t`t<Template>ОсновнаяСхемаКомпоновкиДанных</Template>"
$x = Replace-Once $x "`t`t`t<Template>ОсновнаяСхемаКомпоновкиДанных</Template>" $children 'состав отчета'
Save "$src\$Name.xml" $x
$typeId = ([xml]$x).MetaDataObject.ExternalReport.InternalInfo.GeneratedType.TypeId

$t = Read-Text (Join-Path $here 'template\ФормаОтчета.xml')
Save "$dst\Forms\ФормаОтчета.xml" ([regex]::Replace($t, '<Form uuid="[^"]+">', "<Form uuid=`"$($U.Form)`">"))
#endregion

#region Форма: стандартная форма отчета СКД + два флажка над результатом
$c = Read-Container (Join-Path $here 'template\Form.bin')
$f = $utf8Bom.GetString($c['form'].Data).TrimStart([char]0xFEFF) -replace "`r?`n", "`n"
$f = Replace-Once $f '{"ru","Отчет  Анализ эффективности маркетинговых мероприятий"}' '{"ru","Анализ продаж и остатков (цены на 5 и на 0)"}' 'заголовок'
$f = Replace-Once $f "},2,2},`n{09ccdc77" "},4,2},`n{09ccdc77" 'счетчик идентификаторов'
$f = Replace-Once $f "{2,`n{236a17b3-7f44-46d9-a907-75f9cdc61ab5,1," "{4,`n{236a17b3-7f44-46d9-a907-75f9cdc61ab5,1," 'число элементов формы'
$f = Replace-Once $f "{18,8,33,512,292," "{18,8,58,512,292," 'поле результата (свойства)'
$f = Replace-Once $f "{8,8,33,512,292,1," "{8,8,58,512,292,1," 'поле результата (положение)'
function Checkbox([int]$id, [string]$nm, [string]$title, [int]$x1, [int]$w, [int]$tab) {
    $ev = "$($nm)ПриИзменении"
    $evTitle = ($title + ' при изменении')
@"
{35af3d93-d7c7-4a2e-a8eb-bac87a1a3f26,$id,
{1,
{
{
{10,1,
{3,4,
{0}
},
{3,4,
{0}
},
{6,3,0,1},0,
{3,3,
{-22}
},
{3,4,
{0}
},
{3,4,
{0}
},
{3,3,
{-7}
},
{3,3,
{-21}
},
{3,0,
{0},0,0,0,48312c09-257f-4b29-b280-284dd89efc1e},
{1,0}
},4,
{1,1,
{"ru","$title"}
},1,0,1},1,0,0},
{1,
{2147483647,e1692cc2-605b-4535-84dd-28440238746c,
{3,"$ev",
{1,"$ev",
{1,1,
{"ru","$evTitle"}
},
{1,1,
{"ru","$evTitle"}
},
{1,1,
{"ru","$evTitle"}
},
{4,0,
{0},"",-1,-1,1,0,""},
{0,0,0}
}
}
}
}
},
{8,$x1,33,$($x1 + $w),52,1,
{0,
{2,-1,6,0},
{2,-1,6,0}
},
{0,
{2,$id,0,19},
{2,-1,6,0}
},
{0,
{2,-1,6,0},
{2,-1,6,0}
},
{0,
{2,$id,2,$w},
{2,-1,6,0}
},
{0,
{2,-1,6,0},
{2,-1,6,0}
},
{0,
{2,-1,6,0},
{2,-1,6,0}
},1,
{0,$id,1},0,1,
{0,$id,3},0,0,0,0,$tab,$tab,0,0},
{14,"$nm",4294967295,0,0,0},
{0}
}
"@ -replace "`r?`n", "`n"
}
$last = "{14,`"ДействияФормы`",0,0,0,0},`n{0}`n}"
$f = Replace-Once $f $last ($last + ",`n" + (Checkbox 3 'ПоНоменклатуре' 'Расшифровка по номенклатуре' 8 170 3) +
    ",`n" + (Checkbox 4 'ПоХарактеристике' 'Расшифровка по характеристике' 190 180 4)) 'флажки после панели действий'
$f = Replace-Once $f "{`n{1},2,`n{1,`n{`n{1},0,0,1,`"ОтчетОбъект`"," "{`n{1},4,`n{1,`n{`n{1},0,0,1,`"ОтчетОбъект`"," 'счетчик реквизитов'
$bind = "{2,`n{3,`n{2,`n{1},`n{0,$($U.AttrNom)}`n}`n},`n{4,`n{2,`n{1},`n{0,$($U.AttrChar)}`n}`n}`n}"
$f = Replace-Once $f "{0}`n},`n{343b4e00" ($bind + "`n},`n{343b4e00") 'привязка флажков к реквизитам отчета'
# Событие формы ПриОткрытии (образец — форма Регламенты\ВыгрузкаВПанель)
$onOpen = "{1,`n{70001,e1692cc2-605b-4535-84dd-28440238746c,`n{3,`"ПриОткрытии`",`n{1,`"ПриОткрытии`",`n{1,1,`n{`"ru`",`"При открытии`"}`n},`n{1,1,`n{`"ru`",`"При открытии`"}`n},`n{1,1,`n{`"ru`",`"При открытии`"}`n},`n{4,0,`n{0},`"`",-1,-1,1,0,`"`"},`n{0,0,0}`n}`n}`n}`n}"
$f = Replace-Once $f "{0},1,1}`n},`n{0},1,4,1,0,0,0," ("{0},1,1}`n},`n" + $onOpen + ",1,4,1,0,0,0,") 'событие ПриОткрытии'
$f = [regex]::Replace($f, '\{"#",[0-9a-f-]{36}\}', "{`"#`",$typeId}")
$c['form'].Data = [byte[]]($utf8Bom.GetPreamble() + [Text.Encoding]::UTF8.GetBytes(($f -replace "`n", $CR)))
$m = Read-Text (Join-Path $here "$($Name)_МодульФормы.bsl")
$c['module'].Data = [byte[]]($utf8Bom.GetPreamble() + [Text.Encoding]::UTF8.GetBytes(($m -replace "`n", $CR)))
Write-Container "$dst\Forms\ФормаОтчета\Ext\Form.bin" $c
#endregion

#region Схема компоновки
$tp = "$dst\Templates\ОсновнаяСхемаКомпоновкиДанных\Ext\Template.xml"
$s = Read-Text $tp
$q = Read-Text (Join-Path $here 'Запрос.txt')
$s = [regex]::Replace($s, '(?s)<query>.*?</query>', { param($mm) '<query>' + (Esc $q.TrimEnd()) + '</query>' })
function Field([string]$path, [string]$title) {
    "`t`t<field xsi:type=`"DataSetFieldField`">`n`t`t`t<dataPath>$path</dataPath>`n`t`t`t<field>$path</field>`n`t`t`t<title xsi:type=`"v8:LocalStringType`">`n`t`t`t`t<v8:item>`n`t`t`t`t`t<v8:lang>ru</v8:lang>`n`t`t`t`t`t<v8:content>$title</v8:content>`n`t`t`t`t</v8:item>`n`t`t`t</title>`n`t`t</field>`n"
}
$s = Replace-Once $s "`t`t<field xsi:type=`"DataSetFieldField`">`n`t`t`t<dataPath>План</dataPath>" `
    ((Field 'ГруппаЦены' 'Группа цен') + (Field 'Товар' 'Номенклатура') + (Field 'ХарактеристикаТовара' 'Характеристика') +
     (Field 'СуммаПродажФакт' 'Сумма продаж по фактической стоимости, руб.') +
     "`t`t<field xsi:type=`"DataSetFieldField`">`n`t`t`t<dataPath>План</dataPath>") 'новые поля набора'
# % выполнения плана — всегда от фактической выручки (Продажи.Стоимость), независимо от «Сумма продаж считать»
$s = Replace-Once $s '<expression>Выбор Когда Сумма(План) = 0 Тогда 0 Иначе Сумма(СуммаПродаж) / Сумма(План) * 100 Конец</expression>' `
    '<expression>Выбор Когда Сумма(План) = 0 Тогда 0 Иначе Сумма(СуммаПродажФакт) / Сумма(План) * 100 Конец</expression>' 'формула % выполнения'
$s = Replace-Once $s "`t<totalField>`n`t`t<dataPath>ПроцентВыполнения</dataPath>" `
    "`t<totalField>`n`t`t<dataPath>СуммаПродажФакт</dataPath>`n`t`t<expression>Сумма(СуммаПродажФакт)</expression>`n`t</totalField>`n`t<totalField>`n`t`t<dataPath>ПроцентВыполнения</dataPath>" 'ресурс СуммаПродажФакт'
# Сортировка по виду номенклатуры: элемент порядка в настройках варианта, по умолчанию выключен
$order = "`t`t`t<dcsset:order>`n`t`t`t`t<dcsset:item xsi:type=`"dcsset:OrderItemField`">`n`t`t`t`t`t<dcsset:use>false</dcsset:use>`n`t`t`t`t`t<dcsset:field>Товар.ВидНоменклатуры</dcsset:field>`n`t`t`t`t`t<dcsset:orderType>Asc</dcsset:orderType>`n`t`t`t`t</dcsset:item>`n`t`t`t</dcsset:order>`n"
# Отбор «Магазин в списке», по умолчанию выключен
$shopFilter = "`t`t`t`t<dcsset:item xsi:type=`"dcsset:FilterItemComparison`">`n`t`t`t`t`t<dcsset:use>false</dcsset:use>`n`t`t`t`t`t<dcsset:left xsi:type=`"dcscor:Field`">Магазин</dcsset:left>`n`t`t`t`t`t<dcsset:comparisonType>InList</dcsset:comparisonType>`n`t`t`t`t`t<dcsset:userSettingID>$(Get-Uuid 'filter-shop')</dcsset:userSettingID>`n`t`t`t`t`t<dcsset:userSettingPresentation xsi:type=`"v8:LocalStringType`">`n`t`t`t`t`t`t<v8:item>`n`t`t`t`t`t`t`t<v8:lang>ru</v8:lang>`n`t`t`t`t`t`t`t<v8:content>Магазин в списке</v8:content>`n`t`t`t`t`t`t</v8:item>`n`t`t`t`t`t</dcsset:userSettingPresentation>`n`t`t`t`t</dcsset:item>`n"
$s = Replace-Once $s "`t`t`t</dcsset:filter>`n`t`t`t<dcsset:dataParameters>" ($shopFilter + "`t`t`t</dcsset:filter>`n" + $order + "`t`t`t<dcsset:dataParameters>") 'отбор по магазину и порядок по виду номенклатуры'
function Param([string]$nm, [string]$title) {
    "`t<parameter>`n`t`t<name>$nm</name>`n`t`t<title xsi:type=`"v8:LocalStringType`">`n`t`t`t<v8:item>`n`t`t`t`t<v8:lang>ru</v8:lang>`n`t`t`t`t<v8:content>$title</v8:content>`n`t`t`t</v8:item>`n`t`t</title>`n`t`t<valueType>`n`t`t`t<v8:Type>xs:boolean</v8:Type>`n`t`t</valueType>`n`t`t<value xsi:type=`"xs:boolean`">false</value>`n`t`t<useRestriction>true</useRestriction>`n`t</parameter>`n"
}
# Параметры виртуальных таблиц (Продажи.Обороты, ТоварыНаСкладах.Остатки) СКД создает сама и показывает в настройках;
# в запросе периоды заданы явно (&НачалоРасчета, &КонецРасчета), поэтому эти параметры скрыты.
function DateParam([string]$nm, [string]$title) {
    "`t<parameter>`n`t`t<name>$nm</name>`n`t`t<title xsi:type=`"v8:LocalStringType`">`n`t`t`t<v8:item>`n`t`t`t`t<v8:lang>ru</v8:lang>`n`t`t`t`t<v8:content>$title</v8:content>`n`t`t`t</v8:item>`n`t`t</title>`n`t`t<valueType>`n`t`t`t<v8:Type>xs:dateTime</v8:Type>`n`t`t`t<v8:DateQualifiers>`n`t`t`t`t<v8:DateFractions>DateTime</v8:DateFractions>`n`t`t`t</v8:DateQualifiers>`n`t`t</valueType>`n`t`t<value xsi:type=`"xs:dateTime`">0001-01-01T00:00:00</value>`n`t`t<useRestriction>true</useRestriction>`n`t</parameter>`n"
}
$s = Replace-Once $s "`t<settingsVariant>" ((Param 'ДетальноПоНоменклатуре' 'Детально по номенклатуре') + (Param 'ДетальноПоХарактеристике' 'Детально по характеристике') +
    (DateParam 'НачалоПериода' 'Начало периода') + (DateParam 'КонецПериода' 'Конец периода') + (DateParam 'Период' 'Период') + "`t<settingsVariant>") 'служебные параметры'
Save $tp $s
#endregion

$m = Read-Text (Join-Path $here "$($Name)_МодульОбъекта.bsl")
Save "$dst\Ext\ObjectModule.bsl" $m

Write-Host "Исходники: $src"
if (-not $Base) { return }

$erf = Join-Path $here "$Name.erf"
$log = Join-Path $env:TEMP 'bl-build-sales-stock.log'
Remove-Item $log, $erf -ErrorAction SilentlyContinue
$p = Start-Process $Platform -ArgumentList "DESIGNER /F `"$Base`" /DisableStartupDialogs /DisableStartupMessages /LoadExternalDataProcessorOrReportFromFiles `"$src\$Name.xml`" `"$erf`" /Out `"$log`"" -PassThru -Wait
$out = if (Test-Path $log) { (Get-Content $log -Encoding Default) -join "`n" } else { '' }
Write-Host "сборка -> $($p.ExitCode) $out"
if ($p.ExitCode -ne 0 -or -not (Test-Path $erf)) { throw 'не удалось собрать .erf' }
Write-Host "готово: $erf"
