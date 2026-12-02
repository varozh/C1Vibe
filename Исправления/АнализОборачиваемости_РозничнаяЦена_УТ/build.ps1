# Собирает внешний отчёт «Анализ оборачиваемости выпущенной продукции (с розничной ценой)» (УТ 10.3).
# Схема берётся из СхемаИзБазы.xml (выгрузка ОсновнойСхемыКомпоновкиДанных отчёта рабочей базы),
# в неё добавляется поле ЦенаРозн (текущая цена «Розничная БЛ базовая»).
#
#   build.ps1 [-UtBase <файловая база с конфигурацией УТ>]
# Без -UtBase только генерирует src.
param(
    [string]$UtBase,
    [string]$Platform = 'C:\Program Files (x86)\1cv8\8.3.12.1790\bin\1cv8.exe'
)

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$Name = 'АнализОборачиваемостиВыпущеннойПродукцииРознЦена'
$Title = 'Анализ оборачиваемости выпущенной продукции (с розничной ценой)'
$src = Join-Path $here 'src'
$utf8Bom = New-Object System.Text.UTF8Encoding($true)

. (Join-Path $here 'schema.ps1')
function Save([string]$path, [string]$text) {
    New-Item -ItemType Directory -Force (Split-Path -Parent $path) | Out-Null
    [IO.File]::WriteAllText($path, ($text -replace "`r?`n", "`r`n"), $utf8Bom)
}

Save "$src\$Name\Templates\ОсновнаяСхемаКомпоновкиДанных\Ext\Template.xml" (Get-ReportSchema $here)

$mod = (Read-Text (Join-Path $here "${Name}_МодульОбъекта.bsl"))
Save "$src\$Name\Ext\ObjectModule.bsl" $mod

#region Метаданные
$ns = 'xmlns="http://v8.1c.ru/8.3/MDClasses" xmlns:app="http://v8.1c.ru/8.2/managed-application/core" xmlns:cfg="http://v8.1c.ru/8.1/data/enterprise/current-config" xmlns:cmi="http://v8.1c.ru/8.2/managed-application/cmi" xmlns:ent="http://v8.1c.ru/8.1/data/enterprise" xmlns:lf="http://v8.1c.ru/8.2/managed-application/logform" xmlns:style="http://v8.1c.ru/8.1/data/ui/style" xmlns:sys="http://v8.1c.ru/8.1/data/ui/fonts/system" xmlns:v8="http://v8.1c.ru/8.1/data/core" xmlns:v8ui="http://v8.1c.ru/8.1/data/ui" xmlns:web="http://v8.1c.ru/8.1/data/ui/colors/web" xmlns:win="http://v8.1c.ru/8.1/data/ui/colors/windows" xmlns:xen="http://v8.1c.ru/8.3/xcf/enums" xmlns:xpr="http://v8.1c.ru/8.3/xcf/predef" xmlns:xr="http://v8.1c.ru/8.3/xcf/readable" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" version="2.6"'
Save "$src\$Name.xml" @"
<?xml version="1.0" encoding="UTF-8"?>
<MetaDataObject $ns>
	<ExternalReport uuid="903deba5-3ea4-4cfc-80b9-910e1cf42e69">
		<InternalInfo>
			<xr:ContainedObject>
				<xr:ClassId>e41aff26-25cf-4bb6-b6c1-3f478a75f374</xr:ClassId>
				<xr:ObjectId>a20dd86d-c657-4fa4-b0a8-32343149f070</xr:ObjectId>
			</xr:ContainedObject>
			<xr:GeneratedType name="ExternalReportObject.$Name" category="Object">
				<xr:TypeId>4f52d09c-4147-4c18-813e-77d2ac488171</xr:TypeId>
				<xr:ValueId>1ee5376a-3728-4e9f-bfa7-4efd65cf62b9</xr:ValueId>
			</xr:GeneratedType>
		</InternalInfo>
		<Properties>
			<Name>$Name</Name>
			<Synonym>
				<v8:item>
					<v8:lang>ru</v8:lang>
					<v8:content>$Title</v8:content>
				</v8:item>
			</Synonym>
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
	<Template uuid="5b756f05-4ccf-4641-bb5a-9eb6ff5f98f1">
		<Properties>
			<Name>ОсновнаяСхемаКомпоновкиДанных</Name>
			<Synonym>
				<v8:item>
					<v8:lang>ru</v8:lang>
					<v8:content>Основная схема компоновки данных</v8:content>
				</v8:item>
			</Synonym>
			<Comment/>
			<TemplateType>DataCompositionSchema</TemplateType>
		</Properties>
	</Template>
</MetaDataObject>
"@
#endregion

Write-Host "Исходники: $src"
if (-not $UtBase) { return }

$erf = Join-Path $here "${Name}.erf"
$log = Join-Path $env:TEMP 'bl-build-oborach.log'
Remove-Item $log, $erf -ErrorAction SilentlyContinue
$p = Start-Process $Platform -ArgumentList "DESIGNER /F `"$UtBase`" /DisableStartupDialogs /DisableStartupMessages /LoadExternalDataProcessorOrReportFromFiles `"$src\$Name.xml`" `"$erf`" /Out `"$log`"" -PassThru -Wait
$out = if (Test-Path $log) { (Get-Content $log -Encoding Default) -join "`n" } else { '' }
Write-Host "сборка -> $($p.ExitCode) $out"
if ($p.ExitCode -ne 0 -or -not (Test-Path $erf)) { throw 'не удалось собрать .erf' }
Write-Host "готово: $erf"
