# Собирает внешний отчет «Соревнование: сумма продаж на одного посетителя» (Розница).
# Отчет только на СКД (без формы и без типов конфигурации), поэтому собирается в пустой файловой базе.
#   build.ps1 [-Base <файловая база>]   без -Base только генерирует src
param(
    [string]$Base,
    [string]$Platform = 'C:\Program Files (x86)\1cv8\8.3.12.1790\bin\1cv8.exe'
)
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$Name = 'СоревнованиеПродажиНаПосетителя'
$Title = 'Соревнование: сумма продаж на одного посетителя'
$src = Join-Path $here "src\xml"
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
function Save([string]$path, [string]$text) {
    New-Item -ItemType Directory -Force (Split-Path -Parent $path) | Out-Null
    [IO.File]::WriteAllText($path, $text, $utf8Bom)
}
function Esc([string]$s) { [Security.SecurityElement]::Escape($s) }
function Get-LStr([string]$s) { "<v8:item><v8:lang>ru</v8:lang><v8:content>$(Esc $s)</v8:content></v8:item>" }

$ns = 'xmlns="http://v8.1c.ru/8.3/MDClasses" xmlns:app="http://v8.1c.ru/8.2/managed-application/core" xmlns:cfg="http://v8.1c.ru/8.1/data/enterprise/current-config" xmlns:cmi="http://v8.1c.ru/8.2/managed-application/cmi" xmlns:ent="http://v8.1c.ru/8.1/data/enterprise" xmlns:lf="http://v8.1c.ru/8.2/managed-application/logform" xmlns:style="http://v8.1c.ru/8.1/data/ui/style" xmlns:sys="http://v8.1c.ru/8.1/data/ui/fonts/system" xmlns:v8="http://v8.1c.ru/8.1/data/core" xmlns:v8ui="http://v8.1c.ru/8.1/data/ui" xmlns:web="http://v8.1c.ru/8.1/data/ui/colors/web" xmlns:win="http://v8.1c.ru/8.1/data/ui/colors/windows" xmlns:xen="http://v8.1c.ru/8.3/xcf/enums" xmlns:xpr="http://v8.1c.ru/8.3/xcf/predef" xmlns:xr="http://v8.1c.ru/8.3/xcf/readable" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" version="2.6"'

#region Корневой объект и описание макета
Save "$src\$Name.xml" @"
<?xml version="1.0" encoding="UTF-8"?>
<MetaDataObject $ns>
	<ExternalReport uuid="7c1f6a52-3b8e-4d27-9e0a-51f2c8d4b613">
		<InternalInfo>
			<xr:ContainedObject>
				<xr:ClassId>e41aff26-25cf-4bb6-b6c1-3f478a75f374</xr:ClassId>
				<xr:ObjectId>2a9d4e17-6c3b-48f5-a0e2-9b7d1c5f8e34</xr:ObjectId>
			</xr:ContainedObject>
			<xr:GeneratedType name="ExternalReportObject.$Name" category="Object">
				<xr:TypeId>b5e83c21-7f4a-4d96-8b1e-3a6c0d9f2e75</xr:TypeId>
				<xr:ValueId>4f0a9b38-2d6e-4c71-95b3-e8a1c7d2f046</xr:ValueId>
			</xr:GeneratedType>
		</InternalInfo>
		<Properties>
			<Name>$Name</Name>
			<Synonym>$(Get-LStr $Title)</Synonym>
			<Comment/>
			<DefaultForm/>
			<AuxiliaryForm/>
			<MainDataCompositionSchema>ExternalReport.$Name.Template.ОсновнаяСхемаКомпоновкиДанных</MainDataCompositionSchema>
			<DefaultSettingsForm/>
			<AuxiliarySettingsForm/>
			<DefaultVariantForm/>
			<VariantsStorage/>
			<SettingsStorage/>
		</Properties>
		<ChildObjects>
			<Template>ОсновнаяСхемаКомпоновкиДанных</Template>
		</ChildObjects>
	</ExternalReport>
</MetaDataObject>
"@
Save "$src\$Name\Templates\ОсновнаяСхемаКомпоновкиДанных.xml" @"
<?xml version="1.0" encoding="UTF-8"?>
<MetaDataObject $ns>
	<Template uuid="e3b7d4a9-1c62-4f85-b0d3-7a29e6c1f584">
		<Properties>
			<Name>ОсновнаяСхемаКомпоновкиДанных</Name>
			<Synonym>$(Get-LStr 'Основная схема компоновки данных')</Synonym>
			<Comment/>
			<TemplateType>DataCompositionSchema</TemplateType>
		</Properties>
	</Template>
</MetaDataObject>
"@
#endregion

#region Схема компоновки
# поле, заголовок, формат
$fields = @(
    @('Категория', 'Категория', ''),
    @('ГруппаРейтинга', 'Рейтинг', ''),
    @('Куст', 'Куст (территория)', ''),
    @('Участник', 'Участник', ''),
    @('Должность', 'Должность', ''),
    @('Магазин', 'Салон', ''),
    @('ДатаСмены', 'Лучшая смена', 'ДФ=dd.MM.yyyy'),
    @('Продажи', 'Сумма продаж', 'ЧДЦ=2'),
    @('Посетителей', 'Посетителей', 'ЧДЦ=0'),
    @('ПродавцовВСмене', 'Продавцов в смене', 'ЧН=; ЧГ=0'),
    @('Салонов', 'Салонов', 'ЧН=; ЧГ=0'),
    @('Показатель', 'Продажи на 1 посетителя', 'ЧДЦ=2'),
    @('Место', 'Место', 'ЧГ=0'),
    @('Премия', 'Премия, руб.', 'ЧДЦ=2; ЧН=')
)
$fx = foreach ($f in $fields) {
    $app = ''
    if ($f[2]) {
        $app = "<appearance><dcscor:item xsi:type=`"dcsset:SettingsParameterValue`"><dcscor:parameter>Формат</dcscor:parameter><dcscor:value xsi:type=`"v8:LocalStringType`">$(Get-LStr $f[2])</dcscor:value></dcscor:item></appearance>"
    }
    "`t`t<field xsi:type=`"DataSetFieldField`"><dataPath>$($f[0])</dataPath><field>$($f[0])</field><title xsi:type=`"v8:LocalStringType`">$(Get-LStr $f[1])</title>$app</field>"
}
$query = [IO.File]::ReadAllText((Join-Path $here 'src\query.txt'), [Text.Encoding]::UTF8).TrimStart([char]0xFEFF)

$sel = { param($names) ($names | ForEach-Object { "<dcsset:item xsi:type=`"dcsset:SelectedItemField`"><dcsset:field>$_</dcsset:field></dcsset:item>" }) -join '' }
$grp = { param($field) "<dcsset:groupItems><dcsset:item xsi:type=`"dcsset:GroupItemField`"><dcsset:field>$field</dcsset:field><dcsset:groupType>Items</dcsset:groupType><dcsset:periodAdditionType>None</dcsset:periodAdditionType><dcsset:periodAdditionBegin xsi:type=`"xs:dateTime`">0001-01-01T00:00:00</dcsset:periodAdditionBegin><dcsset:periodAdditionEnd xsi:type=`"xs:dateTime`">0001-01-01T00:00:00</dcsset:periodAdditionEnd></dcsset:item></dcsset:groupItems>" }
$ord = { param($pairs) '<dcsset:order>' + (($pairs | ForEach-Object { "<dcsset:item xsi:type=`"dcsset:OrderItemField`"><dcsset:field>$($_[0])</dcsset:field><dcsset:orderType>$($_[1])</dcsset:orderType></dcsset:item>" }) -join '') + '</dcsset:order>' }

$detail = & $sel @('Куст', 'Участник', 'Должность', 'Магазин', 'ДатаСмены', 'Продажи', 'Посетителей', 'ПродавцовВСмене', 'Салонов', 'Показатель', 'Место', 'Премия')

Save "$src\$Name\Templates\ОсновнаяСхемаКомпоновкиДанных\Ext\Template.xml" @"
<?xml version="1.0" encoding="UTF-8"?>
<DataCompositionSchema xmlns="http://v8.1c.ru/8.1/data-composition-system/schema" xmlns:dcscom="http://v8.1c.ru/8.1/data-composition-system/common" xmlns:dcscor="http://v8.1c.ru/8.1/data-composition-system/core" xmlns:dcsset="http://v8.1c.ru/8.1/data-composition-system/settings" xmlns:v8="http://v8.1c.ru/8.1/data/core" xmlns:v8ui="http://v8.1c.ru/8.1/data/ui" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
	<dataSource>
		<name>ИсточникДанных1</name>
		<dataSourceType>Local</dataSourceType>
	</dataSource>
	<dataSet xsi:type="DataSetQuery">
		<name>НаборДанных1</name>
$($fx -join "`r`n")
		<dataSource>ИсточникДанных1</dataSource>
		<query>$(Esc $query)</query>
	</dataSet>
	<totalField>
		<dataPath>Премия</dataPath>
		<expression>Сумма(Премия)</expression>
	</totalField>
	<parameter>
		<name>ПериодСоревнования</name>
		<title xsi:type="v8:LocalStringType">$(Get-LStr 'Период соревнования')</title>
		<valueType><v8:Type>v8:StandardPeriod</v8:Type></valueType>
		<value xsi:type="v8:StandardPeriod"><v8:variant xsi:type="v8:StandardPeriodVariant">Custom</v8:variant><v8:startDate>2026-11-27T00:00:00</v8:startDate><v8:endDate>2026-11-29T23:59:59</v8:endDate></value>
		<useRestriction>false</useRestriction>
	</parameter>
	<parameter>
		<name>ДатаНачала</name>
		<title xsi:type="v8:LocalStringType">$(Get-LStr 'Дата начала')</title>
		<valueType><v8:Type>xs:dateTime</v8:Type><v8:DateQualifiers><v8:DateFractions>DateTime</v8:DateFractions></v8:DateQualifiers></valueType>
		<value xsi:type="xs:dateTime">0001-01-01T00:00:00</value>
		<useRestriction>true</useRestriction>
		<expression>НачалоПериода(&amp;ПериодСоревнования.ДатаНачала, "День")</expression>
	</parameter>
	<parameter>
		<name>ДатаОкончания</name>
		<title xsi:type="v8:LocalStringType">$(Get-LStr 'Дата окончания')</title>
		<valueType><v8:Type>xs:dateTime</v8:Type><v8:DateQualifiers><v8:DateFractions>DateTime</v8:DateFractions></v8:DateQualifiers></valueType>
		<value xsi:type="xs:dateTime">0001-01-01T00:00:00</value>
		<useRestriction>true</useRestriction>
		<expression>КонецПериода(&amp;ПериодСоревнования.ДатаОкончания, "День")</expression>
	</parameter>
	<parameter>
		<name>МинимумПосетителей</name>
		<title xsi:type="v8:LocalStringType">$(Get-LStr 'Минимум посетителей за смену (смены с меньшим числом не участвуют)')</title>
		<valueType><v8:Type>xs:decimal</v8:Type><v8:NumberQualifiers><v8:Digits>10</v8:Digits><v8:FractionDigits>0</v8:FractionDigits><v8:AllowedSign>Nonnegative</v8:AllowedSign></v8:NumberQualifiers></valueType>
		<value xsi:type="xs:decimal">10</value>
		<useRestriction>false</useRestriction>
	</parameter>
	<settingsVariant>
		<dcsset:name>Основной</dcsset:name>
		<dcsset:presentation xsi:type="v8:LocalStringType">$(Get-LStr $Title)</dcsset:presentation>
		<dcsset:settings xmlns:style="http://v8.1c.ru/8.1/data/ui/style" xmlns:sys="http://v8.1c.ru/8.1/data/ui/fonts/system" xmlns:web="http://v8.1c.ru/8.1/data/ui/colors/web" xmlns:win="http://v8.1c.ru/8.1/data/ui/colors/windows">
			<dcsset:selection>$(& $sel @('Премия'))</dcsset:selection>
			<dcsset:filter>
				<dcsset:item xsi:type="dcsset:FilterItemComparison">
					<dcsset:use>false</dcsset:use>
					<dcsset:left xsi:type="dcscor:Field">Куст</dcsset:left>
					<dcsset:comparisonType>Equal</dcsset:comparisonType>
					<dcsset:right xsi:type="xs:string"></dcsset:right>
				</dcsset:item>
				<dcsset:item xsi:type="dcsset:FilterItemComparison">
					<dcsset:use>false</dcsset:use>
					<dcsset:left xsi:type="dcscor:Field">Премия</dcsset:left>
					<dcsset:comparisonType>Greater</dcsset:comparisonType>
					<dcsset:right xsi:type="xs:decimal">0</dcsset:right>
				</dcsset:item>
			</dcsset:filter>
			<dcsset:dataParameters>
				<dcscor:item xsi:type="dcsset:SettingsParameterValue">
					<dcscor:parameter>ПериодСоревнования</dcscor:parameter>
					<dcscor:value xsi:type="v8:StandardPeriod"><v8:variant xsi:type="v8:StandardPeriodVariant">Custom</v8:variant><v8:startDate>2026-11-27T00:00:00</v8:startDate><v8:endDate>2026-11-29T23:59:59</v8:endDate></dcscor:value>
				</dcscor:item>
				<dcscor:item xsi:type="dcsset:SettingsParameterValue">
					<dcscor:parameter>МинимумПосетителей</dcscor:parameter>
					<dcscor:value xsi:type="xs:decimal">10</dcscor:value>
				</dcscor:item>
			</dcsset:dataParameters>
			<dcsset:outputParameters>
				<dcscor:item xsi:type="dcsset:SettingsParameterValue">
					<dcscor:parameter>Заголовок</dcscor:parameter>
					<dcscor:value xsi:type="xs:string">$(Esc $Title)</dcscor:value>
				</dcscor:item>
				<dcscor:item xsi:type="dcsset:SettingsParameterValue">
					<dcscor:parameter>ВыводитьОтбор</dcscor:parameter>
					<dcscor:value xsi:type="dcsset:DataCompositionTextOutputType">DontOutput</dcscor:value>
				</dcscor:item>
			</dcsset:outputParameters>
			<dcsset:item xsi:type="dcsset:StructureItemGroup">
				$(& $grp 'Категория')
				$(& $ord @(,@('Категория', 'Asc')))
				<dcsset:selection><dcsset:item xsi:type="dcsset:SelectedItemAuto"/></dcsset:selection>
				<dcsset:item xsi:type="dcsset:StructureItemGroup">
					$(& $grp 'ГруппаРейтинга')
					$(& $ord @(,@('ГруппаРейтинга', 'Asc')))
					<dcsset:selection><dcsset:item xsi:type="dcsset:SelectedItemAuto"/></dcsset:selection>
					<dcsset:item xsi:type="dcsset:StructureItemGroup">
						$(& $ord @(@('Место', 'Asc'), @('Участник', 'Asc')))
						<dcsset:selection>$detail</dcsset:selection>
					</dcsset:item>
				</dcsset:item>
			</dcsset:item>
		</dcsset:settings>
	</settingsVariant>
</DataCompositionSchema>
"@
#endregion

Write-Host "Исходники: $src"
if (-not $Base) { return }

$erf = Join-Path $here "$Name.erf"
$log = Join-Path $env:TEMP 'bl-build-sorevnovanie.log'
Remove-Item $log, $erf -ErrorAction SilentlyContinue
$p = Start-Process $Platform -ArgumentList "DESIGNER /F `"$Base`" /DisableStartupDialogs /DisableStartupMessages /LoadExternalDataProcessorOrReportFromFiles `"$src\$Name.xml`" `"$erf`" /Out `"$log`"" -PassThru -Wait
$out = if (Test-Path $log) { (Get-Content $log -Encoding Default) -join "`n" } else { '' }
Write-Host "сборка -> $($p.ExitCode) $out"
if ($p.ExitCode -ne 0 -or -not (Test-Path $erf)) { throw 'не удалось собрать .erf' }
Write-Host "готово: $erf"
