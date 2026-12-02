# Готовит доработку конфигурации УТ 10.3 (XML для частичной загрузки) из свежей выгрузки рабочей базы:
#  - отчёт БЛ_АнализОборачиваемостиВыпущеннойПродукции — копия отчёта АнализОборачиваемостиВыпущеннойПродукции
#    с колонкой «Цена розн.»; значения параметров по умолчанию заполняет модуль объекта при создании отчёта
#    (пользователь может пересохранить настройки); форма — копия формы исходного отчёта без заполнения
#    параметров в ПриОткрытии;
#  - отчёт БЛ_НепринятыеПеремещения — внешний отчёт ..\..\НепринятыеПеремещения_УТ\src (форма и СКД);
#  - интерфейс «Полный», меню «Отчеты»: подменю «Отчеты для товароведов» на месте пункта «Отчет по кладовщикам»:
#    новый отчёт об оборачиваемости, «Отчет по кладовщикам», «Непринятые перемещения».
# Если отчёт или подменю уже есть в выгрузке (прошлая доработка установлена), они не добавляются повторно.
# Права в ролях не добавляются: как и у «Отчета по кладовщикам», доступ даёт роль с правами на новые объекты
# (ПолныеПрава).
#
#   build-config.ps1 -DumpRoot <XML-выгрузка рабочей базы>
param([Parameter(Mandatory)][string]$DumpRoot)

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$task = Split-Path -Parent $here
$nepr = 'D:\002_BASE\Vibe\Исправления\НепринятыеПеремещения_УТ'
. (Join-Path $task 'schema.ps1')
. (Join-Path $nepr 'container.ps1')
$src = Join-Path $here 'src'
$utf8Bom = New-Object System.Text.UTF8Encoding($true)

$Submenu = 'Отчеты для товароведов'
$Interface = 'Полный'
$Cls = '0b8c58cb-3d85-44b3-be19-3c5c70017924'          # класс команд и подменю в Interface.bin
$ReportsMenu = '{5,a08d62c1-05ba-4523-8c38-f23d208fe441,4,0,'   # меню «Отчеты» главного меню
$Klad = 'Отчет_ОтчетПоКладовщикам_ОткрытьОтчет'

function Get-Uuid([string]$s) {
    $h = [Security.Cryptography.MD5]::Create().ComputeHash([Text.Encoding]::UTF8.GetBytes("BL-ut-oborach-rozn:" + $s))
    return ([guid]::new($h)).ToString()
}
function Save([string]$path, [string]$text) {
    New-Item -ItemType Directory -Force (Split-Path -Parent $path) | Out-Null
    [IO.File]::WriteAllText($path, ($text.TrimStart([char]0xFEFF) -replace "`r?`n", "`r`n"), $utf8Bom)
}
function Get-ObjType([string]$xml) {
    $o = ([xml]$xml).MetaDataObject.ChildNodes | Where-Object { $_.NodeType -eq 'Element' } | Select-Object -First 1
    $o.InternalInfo.GeneratedType | Where-Object { $_.category -eq 'Object' } | ForEach-Object { $_.TypeId }
}
# Form.bin: тип основного реквизита -> новый отчёт (иначе форма откроет исходный отчёт), заголовок, модуль
function Copy-Form([string]$from, [string]$to, [string]$oldType, [string]$newType, [hashtable]$replace, [string]$module) {
    $c = Read-Container $from
    $f = $utf8Bom.GetString($c['form'].Data).TrimStart([char]0xFEFF)
    $n = ([regex]::Matches($f, [regex]::Escape("{`"#`",$oldType}"))).Count
    if ($n -ne 1) { throw "Form.bin ($to): тип ОтчетОбъект найден $n раз" }
    $f = $f.Replace("{`"#`",$oldType}", "{`"#`",$newType}")
    foreach ($k in $replace.Keys) { if (-not $f.Contains($k)) { throw "Form.bin ($to): нет $k" }; $f = $f.Replace($k, $replace[$k]) }
    $c['form'].Data = [byte[]]($utf8Bom.GetPreamble() + [Text.Encoding]::UTF8.GetBytes($f))
    if ($module) { $c['module'].Data = [byte[]]($utf8Bom.GetPreamble() + [Text.Encoding]::UTF8.GetBytes(($module -replace "`r?`n", "`r`n"))) }
    Write-Container $to $c
}
function Report-Xml([string]$name, [string]$synonym, [string]$comment, [hashtable]$U, [bool]$hasForm) {
    $form = if ($hasForm) { "Report.$name.Form.ФормаОтчета" } else { '' }
    $hdr = (Read-Text "$DumpRoot\Reports\ОтчетПоКладовщикам.xml"); $hdr = $hdr.Substring(0, $hdr.IndexOf('<Report '))
    return $hdr + @"
<Report uuid="$($U.Report)">
		<InternalInfo>
			<xr:GeneratedType name="ReportObject.$name" category="Object">
				<xr:TypeId>$($U.ObjType)</xr:TypeId>
				<xr:ValueId>$($U.ObjValue)</xr:ValueId>
			</xr:GeneratedType>
			<xr:GeneratedType name="ReportManager.$name" category="Manager">
				<xr:TypeId>$($U.MgrType)</xr:TypeId>
				<xr:ValueId>$($U.MgrValue)</xr:ValueId>
			</xr:GeneratedType>
		</InternalInfo>
		<Properties>
			<Name>$name</Name>
			<Synonym>
				<v8:item>
					<v8:lang>ru</v8:lang>
					<v8:content>$synonym</v8:content>
				</v8:item>
			</Synonym>
			<Comment>$comment</Comment>
			<UseStandardCommands>false</UseStandardCommands>
			<DefaultForm>$(if ($form) { $form })</DefaultForm>
			<AuxiliaryForm/>
			<MainDataCompositionSchema>Report.$name.Template.ОсновнаяСхемаКомпоновкиДанных</MainDataCompositionSchema>
			<DefaultSettingsForm/>
			<AuxiliarySettingsForm/>
			<DefaultVariantForm/>
			<VariantsStorage/>
			<SettingsStorage/>
			<IncludeHelpInContents>false</IncludeHelpInContents>
			<ExtendedPresentation/>
			<Explanation/>
		</Properties>
		<ChildObjects>
			<Form>ФормаОтчета</Form>
			<Template>ОсновнаяСхемаКомпоновкиДанных</Template>
		</ChildObjects>
	</Report>
</MetaDataObject>
"@
}
function New-Ids([string]$key) {
    @{ Report = Get-Uuid "$key-report"; ObjType = Get-Uuid "$key-obj-type"; ObjValue = Get-Uuid "$key-obj-value"
       MgrType = Get-Uuid "$key-mgr-type"; MgrValue = Get-Uuid "$key-mgr-value"; Template = Get-Uuid "$key-template"
       Form = Get-Uuid "$key-form"; Item = Get-Uuid "$key-menu" }
}

# Отчёты в подменю (по порядку). Ключи UUID оборачиваемости — как в первой сборке (26.11.2026).
$Reports = @(
    [pscustomobject]@{ Name = 'БЛ_АнализОборачиваемостиВыпущеннойПродукции'; Synonym = 'Анализ оборачиваемости выпущенной продукции (с розничной ценой) (+)'
        U = @{ Report = Get-Uuid 'report'; ObjType = Get-Uuid 'obj-type'; ObjValue = Get-Uuid 'obj-value'; MgrType = Get-Uuid 'mgr-type'; MgrValue = Get-Uuid 'mgr-value'
               Template = Get-Uuid 'template'; Form = Get-Uuid 'form'; Item = Get-Uuid 'menu-report' } },
    [pscustomobject]@{ Name = 'БЛ_НепринятыеПеремещения'; Synonym = 'Непринятые перемещения (без приходного ордера) (+)'; U = (New-Ids 'neprinyatye') }
)
if (Test-Path $src) { Remove-Item $src -Recurse -Force }
$cfg = Read-Text "$DumpRoot\Configuration.xml"
$added = @()

#region 1. Отчёты
foreach ($r in $Reports) {
    if ($cfg -match "<Report>$($r.Name)</Report>") { Write-Host "$($r.Name): уже есть в конфигурации, не добавляется"; continue }
    $added += $r.Name
    $U = $r.U; $dir = "$src\Reports\$($r.Name)"
    if ($r.Name -eq 'БЛ_АнализОборачиваемостиВыпущеннойПродукции') {
        $Base = 'АнализОборачиваемостиВыпущеннойПродукции'
        Save "$src\Reports\$($r.Name).xml" (Report-Xml $r.Name $r.Synonym 'BL: копия отчёта «Анализ оборачиваемости выпущенной продукции» с розничной ценой' $U $true)
        $tplSrc = "$DumpRoot\Reports\$Base\Templates\ОсновнаяСхемаКомпоновкиДанных"
        Save "$dir\Templates\ОсновнаяСхемаКомпоновкиДанных\Ext\Template.xml" (Get-ReportSchema $task -ForConfig -Source "$tplSrc\Ext\Template.xml")
        Save "$dir\Ext\ObjectModule.bsl" (Read-Text (Join-Path $here "$($r.Name)_МодульОбъекта.bsl"))
        Copy-Form "$DumpRoot\Reports\$Base\Forms\ФормаОтчета\Ext\Form.bin" "$dir\Forms\ФормаОтчета\Ext\Form.bin" (Get-ObjType (Read-Text "$DumpRoot\Reports\$Base.xml")) $U.ObjType `
            @{ '{"ru","Отчет  Анализ оборачиваемости выпущенной продукции"}' = "{`"ru`",`"$($r.Synonym)`"}" } (Read-Text (Join-Path $here "$($r.Name)_МодульФормы.bsl"))
        $formXml = "$DumpRoot\Reports\$Base\Forms\ФормаОтчета.xml"
    } else {
        # исходники проверенного внешнего отчёта (25.11.2026). Его build.ps1 на свежей выгрузке не пересобираем:
        # форма «Отчета по кладовщикам», из которой он делает свою, с тех пор доработана.
        $ext = "$nepr\src\НепринятыеПеремещения"
        Save "$src\Reports\$($r.Name).xml" (Report-Xml $r.Name $r.Synonym 'BL: внешний отчёт «Непринятые перемещения (без приходного ордера)»' $U $true)
        $tplSrc = "$ext\Templates\ОсновнаяСхемаКомпоновкиДанных"
        Save "$dir\Templates\ОсновнаяСхемаКомпоновкиДанных\Ext\Template.xml" (Read-Text "$tplSrc\Ext\Template.xml")
        Copy-Form "$ext\Forms\ФормаОтчета\Ext\Form.bin" "$dir\Forms\ФормаОтчета\Ext\Form.bin" (Get-ObjType (Read-Text "$nepr\src\НепринятыеПеремещения.xml")) $U.ObjType @{} ''
        $formXml = "$ext\Forms\ФормаОтчета.xml"
    }
    Save "$dir\Templates\ОсновнаяСхемаКомпоновкиДанных.xml" ([regex]::Replace((Read-Text "$tplSrc.xml"), 'Template uuid="[^"]+"', "Template uuid=`"$($U.Template)`""))
    Save "$dir\Forms\ФормаОтчета.xml" ([regex]::Replace((Read-Text $formXml), '<Form uuid="[^"]+">', "<Form uuid=`"$($U.Form)`">"))
    # Configuration.xml: отчёт после последнего отчёта
    $ms = [regex]::Matches($cfg, "(?m)^(\s*)<Report>[^<]*</Report>\r?\n"); $last = $ms[$ms.Count - 1]
    $cfg = $cfg.Insert($last.Index + $last.Length, "$($last.Groups[1].Value)<Report>$($r.Name)</Report>`r`n")
}
if ($added) { Save "$src\Configuration.xml" $cfg }
#endregion

#region 2. Интерфейс «Полный»
$it = (Read-Text "$DumpRoot\Interfaces\$Interface\Ext\Interface.bin")
$h = [regex]::Match($it, "^\{3,\r\n\{5,$Cls,(\d+),0,(\d+),")
if (-not $h.Success) { throw 'Interface.bin: заголовок' }
$script:maxId = [int]$h.Groups[1].Value; $cmdCount0 = [int]$h.Groups[2].Value; $script:cmdAdd = 0
function Next-Id { $script:maxId++; return $script:maxId }

$kc = [regex]::Match($it, '\{6,([0-9a-f-]{36}),1,88feaf15-7cd4-4fe8-9868-ed69cbea1957,\r\n\{6,([0-9a-f-]{36}),[^\r\n]*\r\n\{"U"\},\r\n\{1,0,[^\r\n]*\r\n\{1,"Отчет\.ОтчетПоКладовщикам: Открыть отчет",[\s\S]*?\r\n\{0,0,0\}\r\n\}\r\n\},\d+,\r\n\{1,1,\r\n\{"ru","Отчет по кладовщикам"\}\r\n\}\r\n\},\r\n')
if (-not $kc.Success) { throw 'Interface.bin: команда Отчет по кладовщикам' }
$kladItem = $kc.Groups[1].Value
$cmdInsertAt = $kc.Index + $kc.Length
$newCmds = ''

# подменю: есть или создаём на месте пункта «Отчет по кладовщикам»
$sm = [regex]::Match($it, "\{6,([0-9a-f-]{36}),1,abde0c9a-18a6-4e0c-bbaa-af26b911b3e6,\r\n\{1,$Cls,(\d+)\},2,\r\n\{1,1,\r\n\{`"ru`",`"$Submenu`"\}")
$newItems = @()
if ($sm.Success) {
    $idMenu = [int]$sm.Groups[2].Value
    Write-Host "Подменю «$Submenu» уже есть (id $idMenu)"
} else {
    $subUuid = Get-Uuid 'menu-submenu'
    $idMenu = Next-Id; $idSubItem = Next-Id
    $newCmds += "{6,$subUuid,1,abde0c9a-18a6-4e0c-bbaa-af26b911b3e6,`r`n{1,$Cls,$idMenu},2,`r`n{1,1,`r`n{`"ru`",`"$Submenu`"}`r`n}`r`n},`r`n"; $script:cmdAdd++
    $ki = [regex]::Match($it, [regex]::Escape($kladItem) + ",\r\n\{8,`"$Klad`",0,\d+,\r\n\{1,1,\r\n\{`"ru`",`"[^`"]*`"\}\r\n\},\d,$Cls,(\d+),1e2,0,0,1,0,\d,0,0\}")
    if (-not $ki.Success) { throw 'Interface.bin: пункт Отчет по кладовщикам' }
    $rm = $it.LastIndexOf($ReportsMenu, $ki.Index)
    if ($rm -lt 0 -or $it.IndexOf("`r`n{-1,0,", $rm) -lt $ki.Index) { throw 'Interface.bin: пункт не в меню «Отчеты»' }
    $it = $it.Remove($ki.Index, $ki.Length).Insert($ki.Index, "$subUuid,`r`n{8,`"`",0,1,`r`n{1,1,`r`n{`"ru`",`"$Submenu`"}`r`n},1,$Cls,$idSubItem,1e2,1,0,1,0,0,0,0}")
    $e = $it.IndexOf("`r`n{-1,0,`r`n{", $rm)
    $lm = [regex]::Match($it.Substring($e), '^\r\n\{-1,0,\r\n\{(\d+),')
    $close = $it.IndexOf('}', $e + $lm.Length)
    $it = $it.Insert($close, ",$Cls,$idSubItem,0")
    $it = $it.Remove($e + $lm.Index, $lm.Length).Insert($e + $lm.Index, "`r`n{-1,0,`r`n{$([int]$lm.Groups[1].Value + 1),")
    # блок подменю пока с «Отчетом по кладовщикам»; отчёты добавляются ниже
    $rm = $it.LastIndexOf($ReportsMenu)
    $it = $it.Insert($rm, "{5,$Cls,$idMenu,0,1,$($ki.Value),`r`n{-1,0,`r`n{0}`r`n}`r`n},`r`n")
    $bc = [regex]::Match($it, '\},(\d+),\r\n\{5,' + $Cls + ',1,0,')
    if (-not $bc.Success) { throw 'Interface.bin: число блоков меню' }
    $it = $it.Remove($bc.Groups[1].Index, $bc.Groups[1].Length).Insert($bc.Groups[1].Index, [string]([int]$bc.Groups[1].Value + 1))
    Write-Host "Создано подменю «$Submenu» (id $idMenu, пункт $idSubItem), «Отчет по кладовщикам» перенесён в него"
}

# пункты отчётов в подменю: оборачиваемость — первой строкой, остальные — в конец
foreach ($r in $Reports) {
    if ($it.Contains("{1,`"Отчет.$($r.Name): Открыть отчет`"")) { Write-Host "$($r.Name): пункт меню уже есть"; continue }
    $id = Next-Id
    $reportUuid = $r.U.Report
    if ($added -notcontains $r.Name) {   # отчёт уже в конфигурации: uuid объекта из выгрузки
        $reportUuid = [regex]::Match((Read-Text "$DumpRoot\Reports\$($r.Name).xml"), '<Report uuid="([^"]+)"').Groups[1].Value
    }
    $newCmds += $kc.Value.Replace($kladItem, $r.U.Item).Replace($kc.Groups[2].Value, $reportUuid).Replace('Отчет.ОтчетПоКладовщикам:', "Отчет.$($r.Name):").Replace('Открыть отчет Отчет по кладовщикам', "Открыть отчет $($r.Synonym)").Replace('"Отчет по кладовщикам"', "`"$($r.Synonym)`""); $script:cmdAdd++
    $item = "$($r.U.Item),`r`n{8,`"Отчет_$($r.Name)_ОткрытьОтчет`",0,1,`r`n{1,1,`r`n{`"ru`",`"$($r.Synonym)`"}`r`n},0,$Cls,$id,1e2,0,0,1,0,0,0,0}"
    $bh = [regex]::Match($it, "\{5,$Cls,$idMenu,0,(\d+),")
    if (-not $bh.Success) { throw "Interface.bin: блок подменю $idMenu" }
    $n = [int]$bh.Groups[1].Value
    if ($r.Name -eq 'БЛ_АнализОборачиваемостиВыпущеннойПродукции') {
        $at = $bh.Index + $bh.Length; $txt = "$item,"
    } else {
        # перед «,\r\n{-1,0,» (конец списка пунктов): «…последний пункт},<новый пункт>,\r\n{-1,0,…»
        $at = $it.IndexOf(",`r`n{-1,0,", $bh.Index); $txt = ",$item"
    }
    $it = $it.Insert($at, $txt)
    $it = $it.Remove($bh.Index, $bh.Length).Insert($bh.Index, "{5,$Cls,$idMenu,0,$($n + 1),")
    Write-Host "Пункт «$($r.Synonym)» (id $id) добавлен в подменю"
}
$it = $it.Insert($cmdInsertAt, $newCmds)
$it = $it.Substring(0, $h.Index) + "{3,`r`n{5,$Cls,$script:maxId,0,$($cmdCount0 + $script:cmdAdd)," + $it.Substring($h.Index + $h.Length)
# проверка синтаксиса: баланс скобок и число «,,» / «}\r\n{» как в исходном интерфейсе
$orig = Read-Text "$DumpRoot\Interfaces\$Interface\Ext\Interface.bin"
foreach ($t in @(@('{', '}'))) {
    $bal = { param($x) ([regex]::Matches($x, '\{')).Count - ([regex]::Matches($x, '\}')).Count }
    if ((& $bal $it) -ne (& $bal $orig)) { throw 'Interface.bin: нарушен баланс скобок' }
}
foreach ($p in ',,', "\}\r\n\{") {
    if (([regex]::Matches($it, $p)).Count -ne ([regex]::Matches($orig, $p)).Count) { throw "Interface.bin: лишнее или пропущенное «$p»" }
}
if ($script:cmdAdd) {
    Save "$src\Interfaces\$Interface\Ext\Interface.bin" $it
    Copy-Item "$DumpRoot\Interfaces\$Interface.xml" "$src\Interfaces\$Interface.xml"
}
Write-Host "Интерфейс: команд $cmdCount0 -> $($cmdCount0 + $script:cmdAdd), maxId $($h.Groups[1].Value) -> $script:maxId"
#endregion

$files = Get-ChildItem $src -Recurse -File | ForEach-Object { $_.FullName.Substring($src.Length + 1) }
[IO.File]::WriteAllText((Join-Path $here 'files.txt'), ($files -join "`r`n"), $utf8Bom)
Write-Host "XML доработки: $src ($($files.Count) файлов)"
