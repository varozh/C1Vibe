param(
    [string]$Template,
    [string]$Start = '2026-10-01',
    [string]$End = '2026-10-31',
    [string]$Fields = 'Выручка,КПЧ,СреднийЧек',
    [string]$Out
)
$ErrorActionPreference = 'Stop'
$cfg = Get-Content 'D:\002_BASE\Vibe\mcp-retail\config.json' -Raw -Encoding UTF8 | ConvertFrom-Json
$ss = ConvertTo-SecureString ([string]$cfg.passwordEnc)
$b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($ss)
$pwd1 = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($b)
$t = [System.__ComObject]
function GetP($o, $n) { , $t.InvokeMember($n, 'GetProperty', $null, $o, $null) }
function SetP($o, $n, $v) { [void]$t.InvokeMember($n, 'SetProperty', $null, $o, @(, $v)) }
function Call($o, $n) { , $t.InvokeMember($n, 'InvokeMethod', $null, $o, [object[]]$args) }

$conn = New-Object -ComObject V83.COMConnector
$db = $conn.Connect(('Srvr="{0}";Ref="{1}";Usr="{2}";Pwd="{3}";' -f $cfg.server, $cfg.ref, $cfg.user, $pwd1))
function NewO { param($name) if ($args.Count) { , $t.InvokeMember('NewObject', 'InvokeMethod', $null, $db, [object[]](@($name) + $args)) } else { , $t.InvokeMember('NewObject', 'InvokeMethod', $null, $db, [object[]]@($name)) } }
function TypeOf($name) { , (Call $db 'Тип' $name) }

# Схема
$xml = [IO.File]::ReadAllText($Template, [Text.Encoding]::UTF8)
$xml = [regex]::Replace($xml, '<useRestriction>true</useRestriction>(\s*)<expression>Константы\.[^<]*</expression>', '<useRestriction>false</useRestriction>')
$selXml = ($Fields.Split(',') | ForEach-Object { "<dcsset:item xsi:type=`"dcsset:SelectedItemField`"><dcsset:field>$_</dcsset:field></dcsset:item>" }) -join ''
$iS = $xml.IndexOf('<dcsset:settings ')
$a = $xml.IndexOf('<dcsset:selection>', $iS); $z = $xml.IndexOf('</dcsset:selection>', $a) + '</dcsset:selection>'.Length
$xml = $xml.Substring(0, $a) + "<dcsset:selection>$selXml</dcsset:selection>" + $xml.Substring($z)
$a = $xml.IndexOf('<dcsset:item xsi:type="dcsset:StructureItemTable">'); $z = $xml.IndexOf('</dcsset:settings>', $a)
$grpXml = '<dcsset:item xsi:type="dcsset:StructureItemGroup"><dcsset:groupItems><dcsset:item xsi:type="dcsset:GroupItemField"><dcsset:field>Магазин</dcsset:field><dcsset:groupType>Items</dcsset:groupType><dcsset:periodAdditionType>None</dcsset:periodAdditionType><dcsset:periodAdditionBegin xsi:type="xs:dateTime">0001-01-01T00:00:00</dcsset:periodAdditionBegin><dcsset:periodAdditionEnd xsi:type="xs:dateTime">0001-01-01T00:00:00</dcsset:periodAdditionEnd></dcsset:item></dcsset:groupItems><dcsset:order><dcsset:item xsi:type="dcsset:OrderItemAuto"/></dcsset:order><dcsset:selection><dcsset:item xsi:type="dcsset:SelectedItemAuto"/></dcsset:selection></dcsset:item>'
$xml = $xml.Substring(0, $a) + $grpXml + $xml.Substring($z)
$rd = NewO 'XMLReader'
[void](Call $rd 'SetString' $xml)
$ser = GetP $db 'XDTOSerializer'
$fab = GetP $db 'XDTOFactory'
$xt = Call $fab 'Type' 'http://v8.1c.ru/8.1/data-composition-system/schema' 'DataCompositionSchema'
$schema = Call $ser 'ReadXDTO' (Call $fab 'ReadXML' $rd $xt)

# Магазины BL
$q = NewO 'Query'
SetP $q 'Text' @'
ВЫБРАТЬ Магазин.Ссылка ИЗ Справочник.Магазины КАК Магазин
ГДЕ НЕ Магазин.ЭтоГруппа И НЕ Магазин.ПометкаУдаления
И (Магазин.Код = "ЦБР000144"
   ИЛИ (Магазин.Наименование ПОДОБНО "%Business Line%" ИЛИ Магазин.Наименование ПОДОБНО "%BL%" ИЛИ Магазин.Наименование ПОДОБНО "%БЛ%")
       И НЕ Магазин.Наименование ПОДОБНО "%SoLi%" И НЕ Магазин.Наименование ПОДОБНО "%Gesolin%")
'@
$arr = Call (Call (Call $q 'Execute') 'Unload') 'UnloadColumn' 0
$stores = NewO 'ValueList'
[void](Call $stores 'LoadValues' $arr)

# Параметры, как в ПриКомпоновкеРезультата модуля объекта
$cat = GetP (GetP $db 'Catalogs') 'Номенклатура'
$groups = NewO 'ValueList'
$names = @('1.1.25 РЕМНИ','1.1.9 ПЛАТКИ, ПАЛАНТИНЫ','1.2.9. БИЖУТЕРИЯ','2. ГАЛАНТЕРЕЯ','7. ПОДАРОЧНЫЕ СЕРТИФИКАТЫ','7.1. ВНУТРЕННИЕ ПОДАРОЧНЫЕ СЕРТИФИКАТЫ','8. ОБОРУДОВАНИЕ','9.1. ПАКЕТЫ',"3. SoLi's",'4. DUTY STYLE')
if ($Template -match '_orig') { $names = @('7.1. ВНУТРЕННИЕ ПОДАРОЧНЫЕ СЕРТИФИКАТЫ','8. ОБОРУДОВАНИЕ','9.1. ПАКЕТЫ') }
foreach ($n in $names) { [void](Call $groups 'Add' (Call $cat 'FindByDescription' $n $true)) }
$cards = NewO 'ValueList'
[void](Call $cards 'Add' (Call $cat 'FindByCode' 'УТ000045824'))
[void](Call $cards 'Add' (Call $cat 'FindByCode' 'УТ000042038'))

$composer = NewO 'DataCompositionSettingsComposer'
[void](Call $composer 'Initialize' (NewO 'DataCompositionAvailableSettingsSource' $schema))
[void](Call $composer 'LoadSettings' (GetP $schema 'DefaultSettings'))
$st = GetP $composer 'Settings'
$dp = GetP $st 'DataParameters'
$per = NewO 'StandardPeriod' ([datetime]$Start) ([datetime]::Parse($End).AddDays(1).AddSeconds(-1))
[void](Call $dp 'SetParameterValue' 'ПериодОтчета' $per)
[void](Call $dp 'SetParameterValue' 'Магазины' $stores)
[void](Call $dp 'SetParameterValue' 'ИсключаемыеГруппыТоваров' $groups)
[void](Call $dp 'SetParameterValue' 'ПодарочныеКарты' $cards)
$consts = GetP $db 'Constants'
[void](Call $dp 'SetParameterValue' 'ВидПакет' (Call (GetP $consts 'УмКо_ВидНоменклатурыВнутреннийПодарочныйСертификат') 'Get'))
[void](Call $dp 'SetParameterValue' 'ВидПС' (Call (GetP $consts 'УмКо_Пакет') 'Get'))

$tc = NewO 'DataCompositionTemplateComposer'
$tpl = Call $tc 'Execute' $schema $st
$proc = NewO 'DataCompositionProcessor'
[void](Call $proc 'Initialize' $tpl)
$sd = NewO 'SpreadsheetDocument'
$op = NewO 'DataCompositionResultSpreadsheetDocumentOutputProcessor'
[void](Call $op 'SetDocument' $sd)
[void](Call $op 'Output' $proc)
$h = [int](GetP $sd 'TableHeight'); $w = [int](GetP $sd 'TableWidth')
$sb = New-Object Text.StringBuilder
for ($r = 1; $r -le $h; $r++) {
    $vals = for ($c = 1; $c -le $w; $c++) { [string](GetP (Call $sd 'Area' ([int]$r) ([int]$c) ([int]$r) ([int]$c)) 'Text') }
    [void]$sb.AppendLine(($vals -join "`t"))
}
[IO.File]::WriteAllText($Out, $sb.ToString(), (New-Object Text.UTF8Encoding($true)))
"rows: $h -> $Out"