# Готовит доработку конфигурации Розница 1.0: в конфигурацию добавляются
#   - отчет БЛ_АнализЭффективностиММ — копия внешнего отчета ..\src\АнализЭффективностиММ (СКД, обычная форма, модуль);
#   - обработка БЛ_АРММаркетингSMSМегафон — копия внешней обработки ..\src\АРММаркетингSMSМегафон (обычная форма);
#   - два пункта в конец подменю «Отчеты → Маркетинг» интерфейса «Полный».
# Все uuid внешних объектов (объект, реквизиты, ТЧ, формы, макет, типы) заменяются новыми: внешняя обработка — копия
# конфигурационной «Выгрузки в формате мегафона» с теми же uuid реквизитов и формы. Ссылки на тип объекта и ТЧ в Form.bin
# заменяются побайтно (длина uuid не меняется). Явных прав в ролях не добавляет: как и у остальных пунктов подменю
# «Маркетинг», доступ есть у ролей с правами на новые объекты (ПолныеПрава и т. п.).
#
#   build-config.ps1 [-DumpRoot <XML-выгрузка Розницы>]
# Генерирует config\src (XML доработки), files.txt и .bsl модулей.
param(
    [string]$DumpRoot = 'D:\002_BASE\Vibe\Розница'
)

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$ext = Join-Path (Split-Path -Parent $here) 'src'
$src = Join-Path $here 'src'
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$latin1 = [Text.Encoding]::GetEncoding(28591)
$Interface = 'Полный'
$GuidRx = '[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}'

$Objects = @(
    [pscustomobject]@{
        Kind = 'Report'; ExtName = 'АнализЭффективностиММ'; Name = 'БЛ_АнализЭффективностиММ'
        Synonym = 'Анализ эффективности маркетинговых мероприятий'
        Comment = 'BL: копия внешнего отчета «Анализ эффективности маркетинговых мероприятий»'
        Folder = 'Reports'; CfgTag = 'Report'; Prefix = 'Отчет'; Verb = 'Открыть отчет'; ItemVerb = 'ОткрытьОтчет'
        TemplateCmd = 'Отчет.БЛ_ОтчетПоПокупкамКлиентов'
    },
    [pscustomobject]@{
        Kind = 'DataProcessor'; ExtName = 'АРММаркетингSMSМегафон'; Name = 'БЛ_АРММаркетингSMSМегафон'
        Synonym = 'АРМ Маркетинг SMS "Мегафон"'
        Comment = 'BL: копия внешней обработки «АРМ Маркетинг SMS Мегафон»'
        Folder = 'DataProcessors'; CfgTag = 'DataProcessor'; Prefix = 'Обработка'; Verb = 'Открыть обработку'; ItemVerb = 'ОткрытьОбработку'
        TemplateCmd = 'Обработка.ВыгрузкаВФорматеМегафона'
    }
)
$AfterMenuItem = 'Обработка_ВыгрузкаВФорматеМегафона_ОткрытьОбработку'   # последний пункт подменю «Маркетинг»

function Get-Uuid([string]$s) {
    $h = [Security.Cryptography.MD5]::Create().ComputeHash([Text.Encoding]::UTF8.GetBytes("BL-rt-marketing:" + $s))
    return ([guid]::new($h)).ToString()
}
function Save([string]$path, [string]$text) {
    New-Item -ItemType Directory -Force (Split-Path -Parent $path) | Out-Null
    [IO.File]::WriteAllText($path, $text, $utf8Bom)
}
function Read-Text([string]$path) { [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8).TrimStart([char]0xFEFF) }
function Replace-Map([string]$text, $map) {
    foreach ($k in $map.Keys) { $text = $text.Replace($k, $map[$k]) }
    return $text
}

# Модуль формы — из контейнера Form.bin (файл module), для .bsl-копии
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
function Get-FormModule([string]$path) {
    $b = [IO.File]::ReadAllBytes($path); $toc = Read-Block $b 16
    for ($i = 0; $i -lt $toc.Length; $i += 12) {
        $hdr = Read-Block $b ([BitConverter]::ToInt32($toc, $i))
        $nm = [Text.Encoding]::Unicode.GetString($hdr, 20, $hdr.Length - 20).TrimEnd([char]0)
        if ($nm -eq 'module') { return [Text.Encoding]::UTF8.GetString((Read-Block $b ([BitConverter]::ToInt32($toc, $i + 4)))).TrimStart([char]0xFEFF) }
    }
    return ''
}

if (Test-Path $src) { Get-ChildItem $src -Force | Remove-Item -Recurse -Force }
$cfg = Read-Text "$DumpRoot\Configuration.xml"

foreach ($o in $Objects) {
    $eRoot = "$ext\$($o.ExtName)"
    $xmlFiles = @("$eRoot.xml") + @(Get-ChildItem $eRoot -Recurse -File -Filter *.xml | ForEach-Object { $_.FullName })

    # --- карта uuid: все uuid объекта, кроме ClassId (класс внешнего объекта) — на новые
    $map = [ordered]@{}
    foreach ($f in $xmlFiles) {
        $t = Read-Text $f
        if ($f -like '*\Ext\Template.xml') { continue }   # СКД: uuid объекта не содержит
        foreach ($m in [regex]::Matches($t, "(?:uuid=""|<xr:TypeId>|<xr:ValueId>)($GuidRx)")) {
            $g = $m.Groups[1].Value
            if (-not $map.Contains($g)) { $map[$g] = Get-Uuid "$($o.Name):$g" }
        }
    }
    $o | Add-Member -NotePropertyName Uuid -NotePropertyValue $map[[regex]::Match((Read-Text "$eRoot.xml"), "<External\w+ uuid=""($GuidRx)""").Groups[1].Value]

    # --- корневой XML: External* -> объект конфигурации, + тип менеджера, + свойства объекта конфигурации
    $x = Read-Text "$eRoot.xml"
    $x = [regex]::Replace($x, '\s*<xr:ContainedObject>[\s\S]*?</xr:ContainedObject>', '')
    $x = $x.Replace("ExternalDataProcessor", "DataProcessor").Replace("ExternalReport", "Report")
    $x = $x.Replace(".$($o.ExtName).", ".$($o.Name).").Replace("<Name>$($o.ExtName)</Name>", "<Name>$($o.Name)</Name>")
    $x = $x.Replace("$($o.Kind)Object.$($o.ExtName)""", "$($o.Kind)Object.$($o.Name)""")
    $x = Replace-Map $x $map
    $mgr = @"
			<xr:GeneratedType name="$($o.Kind)Manager.$($o.Name)" category="Manager">
				<xr:TypeId>$(Get-Uuid "$($o.Name):mgr-type")</xr:TypeId>
				<xr:ValueId>$(Get-Uuid "$($o.Name):mgr-value")</xr:ValueId>
			</xr:GeneratedType>

"@
    $i = $x.IndexOf("</xr:GeneratedType>") + "</xr:GeneratedType>".Length
    $i = $x.IndexOf("`n", $i) + 1
    $x = $x.Insert($i, $mgr.Replace("`r`n", "`n").Replace("`n", "`r`n").TrimEnd() + "`r`n")
    $p = $x.IndexOf('<Properties>')
    $c = $x.IndexOf('<Comment/>', $p)
    $x = $x.Substring(0, $c) + "<Comment>$($o.Comment)</Comment>`r`n`t`t`t<UseStandardCommands>false</UseStandardCommands>" + $x.Substring($c + '<Comment/>'.Length)
    $e = $x.IndexOf('</Properties>', $p)
    $x = $x.Insert($e, "`t<IncludeHelpInContents>false</IncludeHelpInContents>`r`n`t`t`t<ExtendedPresentation/>`r`n`t`t`t<Explanation/>`r`n`t`t")
    if ($x -match 'External') { throw "$($o.Name): в XML осталось External" }
    Save "$src\$($o.Folder)\$($o.Name).xml" $x

    # --- формы, макеты, модули
    foreach ($f in Get-ChildItem $eRoot -Recurse -File) {
        $rel = $f.FullName.Substring($eRoot.Length + 1)
        $dst = "$src\$($o.Folder)\$($o.Name)\$rel"
        New-Item -ItemType Directory -Force (Split-Path -Parent $dst) | Out-Null
        if ($f.Extension -eq '.bin') {
            $s = $latin1.GetString([IO.File]::ReadAllBytes($f.FullName))
            foreach ($k in $map.Keys) { $s = $s.Replace($k, $map[$k]) }
            [IO.File]::WriteAllBytes($dst, $latin1.GetBytes($s))
            $mod = Get-FormModule $f.FullName
            $formName = Split-Path -Leaf (Split-Path -Parent (Split-Path -Parent $f.FullName))
            if ($mod.Trim()) { Save (Join-Path $here "$($o.Name)_$($formName)_МодульФормы.bsl") $mod }
        } elseif ($f.Name -eq 'Template.xml') {
            Copy-Item $f.FullName $dst
        } elseif ($f.Extension -eq '.bsl') {
            $mod = Read-Text $f.FullName
            Save $dst $mod
            Save (Join-Path $here "$($o.Name)_МодульОбъекта.bsl") $mod
        } else {
            Save $dst (Replace-Map (Read-Text $f.FullName) $map)
        }
    }

    # --- Configuration.xml: после последнего объекта того же вида
    if ($cfg -notmatch "<$($o.CfgTag)>$($o.Name)</$($o.CfgTag)>") {
        $m = [regex]::Matches($cfg, "(?m)^(\s*)<$($o.CfgTag)>[^<]*</$($o.CfgTag)>\r?\n")
        $last = $m[$m.Count - 1]
        $cfg = $cfg.Insert($last.Index + $last.Length, "$($last.Groups[1].Value)<$($o.CfgTag)>$($o.Name)</$($o.CfgTag)>`r`n")
    }
}
Save "$src\Configuration.xml" $cfg

# --- Интерфейс «Полный»: команды «Открыть …» + пункты в конец подменю «Маркетинг»
$it = Read-Text "$DumpRoot\Interfaces\$Interface\Ext\Interface.bin"
$h = [regex]::Match($it, '^\{3,\r?\n\{5,([0-9a-f-]{36}),(\d+),0,(\d+),')
if (-not $h.Success) { throw 'Interface.bin: не разобран заголовок' }
$cls = $h.Groups[1].Value; $maxId = [int]$h.Groups[2].Value; $cmdCount = [int]$h.Groups[3].Value
$after = $AfterMenuItem
$id = $maxId
foreach ($o in $Objects) {
    $id++
    $syn = $o.Synonym.Replace('"', '""')
    $itemUuid = Get-Uuid "$($o.Name):menu-item"
    $cm = [regex]::Match($it, "\{6,($GuidRx),1,($GuidRx),\r?\n\{6,($GuidRx),($GuidRx),0,0,1,\r?\n\{""U""\},\r?\n\{1,0,[^\r\n]*\r?\n\{1,""" + [regex]::Escape("$($o.TemplateCmd): $($o.Verb)") + '",[\s\S]*?\r?\n\{0,0,0\}\r?\n\}\r?\n\},0\},\r?\n')
    if (-not $cm.Success) { throw "Interface.bin: не найдена команда $($o.TemplateCmd)" }
    $oldItem = $cm.Groups[1].Value; $oldObj = $cm.Groups[3].Value
    $oldSyn = [regex]::Match($cm.Value, '\{"ru","((?:[^"]|"")*)"\}').Groups[1].Value
    $newCmd = $cm.Value.Replace($oldItem, $itemUuid).Replace($oldObj, $o.Uuid).Replace("$($o.TemplateCmd): $($o.Verb)", "$($o.Prefix).$($o.Name): $($o.Verb)").Replace("`"$oldSyn`"", "`"$syn`"").Replace("$($o.Verb) $oldSyn`"", "$($o.Verb) $syn`"")
    $it = $it.Insert($cm.Index + $cm.Length, $newCmd)

    # образец пункта меню — пункт этой же команды-образца; вставка — после $after
    $tn = $o.TemplateCmd.Replace('.', '_') + '_' + $o.ItemVerb
    $tm = [regex]::Match($it, [regex]::Escape($oldItem) + ',\r?\n\{8,"' + [regex]::Escape($tn) + '",0,(\d+),\r?\n\{1,1,\r?\n\{"ru","(?:[^"]|"")*"\}\r?\n\},(\d),' + $cls + ',(\d+),(1e2,[0-9,]*\})')
    if (-not $tm.Success) { throw "Interface.bin: не найден пункт меню $tn" }
    $mi = [regex]::Match($it, "$GuidRx,\r?\n\{8,""" + [regex]::Escape($after) + '",0,\d+,\r?\n\{1,1,\r?\n\{"ru","(?:[^"]|"")*"\}\r?\n\},\d,' + $cls + ',\d+,1e2,[0-9,]*\}')
    if (-not $mi.Success) { throw "Interface.bin: не найден пункт меню $after" }
    $nl = if ($mi.Value.Contains("`r`n")) { "`r`n" } else { "`n" }
    $newName = "$($o.Prefix)_$($o.Name)_$($o.ItemVerb)"
    $newMi = ",$itemUuid,$nl{8,`"$newName`",0,$($tm.Groups[1].Value),$nl{1,1,$nl{`"ru`",`"$syn`"}$nl},$($tm.Groups[2].Value),$cls,$id,$($tm.Groups[4].Value)"
    $it = $it.Insert($mi.Index + $mi.Length, $newMi)
    $menuHead = [regex]::Matches($it.Substring(0, $mi.Index), '\{5,([0-9a-f-]{36}),(\d+),0,(\d+),') | Select-Object -Last 1
    $cnt = [int]$menuHead.Groups[3].Value
    $it = $it.Substring(0, $menuHead.Index) + $menuHead.Value.Replace(",0,$cnt,", ",0,$($cnt + 1),") + $it.Substring($menuHead.Index + $menuHead.Length)
    Write-Host "$($o.Name): пункт id $id, подменю $($menuHead.Groups[2].Value): пунктов $cnt -> $($cnt + 1)"
    $after = $newName
}
$h = [regex]::Match($it, '^\{3,\r?\n\{5,([0-9a-f-]{36}),(\d+),0,(\d+),')
$it = $it.Substring(0, $h.Index) + $h.Value.Replace(",$maxId,0,$cmdCount,", ",$id,0,$($cmdCount + $Objects.Count),") + $it.Substring($h.Index + $h.Length)
Save "$src\Interfaces\$Interface\Ext\Interface.bin" $it
Copy-Item "$DumpRoot\Interfaces\$Interface.xml" "$src\Interfaces\$Interface.xml"
Write-Host "Интерфейс: команд $cmdCount -> $($cmdCount + $Objects.Count), maxId $maxId -> $id"

$files = Get-ChildItem $src -Recurse -File | ForEach-Object { $_.FullName.Substring($src.Length + 1) }
[IO.File]::WriteAllText((Join-Path $here 'files.txt'), ($files -join "`r`n"), $utf8Bom)
Write-Host "XML доработки: $src ($($files.Count) файлов)"
