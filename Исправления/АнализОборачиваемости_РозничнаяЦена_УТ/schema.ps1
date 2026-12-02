# Общая часть сборки: схема компоновки отчёта с розничной ценой.
# Get-ReportSchema <каталог задачи>                      — внешний отчёт, исходник СхемаИзБазы.xml (XDTO из рабочей базы).
# Get-ReportSchema <каталог> -ForConfig -Source <xml>    — отчёт конфигурации, исходник Template.xml выгрузки конфигуратора.
# Значения параметров по умолчанию в обоих случаях подставляет модуль объекта: конфигуратор не хранит элементы
# справочников в макете (только DesignTimeValue — пустые ссылки, перечисления, предопределённые).

function Read-Text([string]$path) { [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8).TrimStart([char]0xFEFF) }
function Replace-Once([string]$text, [string]$old, [string]$new, [string]$what) {
    $i = $text.IndexOf($old, [StringComparison]::Ordinal)
    if ($i -lt 0) { throw "Не найдено: $what" }
    if ($text.IndexOf($old, $i + 1, [StringComparison]::Ordinal) -ge 0) { throw "Найдено больше одного: $what" }
    return $text.Substring(0, $i) + $new + $text.Substring($i + $old.Length)
}
function Esc([string]$s) { [Security.SecurityElement]::Escape($s) }
function Title([string]$t, [string]$ind) {
    "$ind<title xsi:type=`"v8:LocalStringType`">`n$ind`t<v8:item>`n$ind`t`t<v8:lang>ru</v8:lang>`n$ind`t`t<v8:content>$t</v8:content>`n$ind`t</v8:item>`n$ind</title>"
}

function Get-ReportSchema([string]$Dir, [switch]$ForConfig, [string]$Source = (Join-Path $Dir 'СхемаИзБазы.xml')) {
    $s = (Read-Text $Source) -replace "`r`n", "`n"

    # 1. Текст запроса
    $q = (Read-Text (Join-Path $Dir 'АнализОборачиваемостиВыпущеннойПродукции_ЗапросСКД.txt')) -replace "`r`n", "`n"
    $m = [regex]::Match($s, '<query>[\s\S]*?</query>')
    if (-not $m.Success) { throw 'Нет текста запроса' }
    $s = $s.Remove($m.Index, $m.Length).Insert($m.Index, '<query>' + (Esc $q.TrimEnd()) + '</query>')

    # 2. Поле набора данных ЦенаРозн
    $fld = "`t`t<field xsi:type=`"DataSetFieldField`">`n`t`t`t<dataPath>ЦенаРозн</dataPath>`n`t`t`t<field>ЦенаРозн</field>`n" + (Title 'Цена розн.' "`t`t`t") + "`n`t`t</field>`n"
    $s = Replace-Once $s "`t`t<dataSource>ИсточникДанных1</dataSource>" ($fld + "`t`t<dataSource>ИсточникДанных1</dataSource>") 'поле ЦенаРозн'

    # 3. Ресурс
    $tot = "`t<totalField>`n`t`t<dataPath>ЦенаРозн</dataPath>`n`t`t<expression>Максимум(ЦенаРозн)</expression>`n`t</totalField>`n"
    $s = $s.Insert($s.IndexOf("`t<parameter>", [StringComparison]::Ordinal), $tot)

    # 4. Вариант: поле ЦенаРозн в общих выбранных полях и в колонке «Розница»
    $sel = { param($ind) "$ind<dcsset:item xsi:type=`"dcsset:SelectedItemField`">`n$ind`t<dcsset:field>ЦенаРозн</dcsset:field>`n$ind</dcsset:item>`n" }
    $old = "`t`t`t`t<dcsset:item xsi:type=`"dcsset:SelectedItemField`">`n`t`t`t`t`t<dcsset:field>ВыпОпту</dcsset:field>"
    $s = Replace-Once $s $old ((& $sel "`t`t`t`t") + $old) 'общие выбранные поля'
    $old = "`t`t`t`t`t`t<dcsset:item xsi:type=`"dcsset:SelectedItemField`">`n`t`t`t`t`t`t`t<dcsset:field>ВыпРозн</dcsset:field>"
    $s = Replace-Once $s $old ((& $sel "`t`t`t`t`t`t") + $old) 'колонка Розн'

    # 5. Параметры данных варианта. Отчёт конфигурации: как в исходном отчёте (пустые ссылки DesignTimeValue).
    # Внешний отчёт (схема из XDTO, база сборки без конфигурации УТ): пустая ссылка стала бы строкой — значение убираем.
    if (-not $ForConfig) {
        foreach ($pn in 'ЛанковаНВ', 'Организация', 'ОптовыеПокупатели') {
            $m = [regex]::Match($s, "(<dcscor:parameter>$pn</dcscor:parameter>\n)\t+<dcscor:value [^>]*CatalogRef[^>]*>0{8}-0{4}-0{4}-0{4}-0{12}</dcscor:value>\n")
            if (-not $m.Success) { throw "вариант: $pn" }
            $s = $s.Remove($m.Index, $m.Length).Insert($m.Index, $m.Groups[1].Value)
        }
    }

    # 6. Отбор по характеристике («Содержит V, Y19») остаётся в настройках, но выключен
    $s = Replace-Once $s "<dcsset:item xsi:type=`"dcsset:FilterItemComparison`">`n`t`t`t`t`t<dcsset:left" "<dcsset:item xsi:type=`"dcsset:FilterItemComparison`">`n`t`t`t`t`t<dcsset:use>false</dcsset:use>`n`t`t`t`t`t<dcsset:left" 'отбор по характеристике'

    # 7. ОптовыеПокупатели — список групп (условие запроса В ИЕРАРХИИ = «в группе из списка»)
    $old = "<value xsi:type=`"dcscor:DesignTimeValue`">Справочник.Контрагенты.ПустаяСсылка</value>`n`t`t<useRestriction>false</useRestriction>`n`t</parameter>"
    $i = $s.IndexOf('<name>ОптовыеПокупатели</name>', [StringComparison]::Ordinal)
    $j = $s.IndexOf($old, $i, [StringComparison]::Ordinal)
    if ($i -lt 0 -or $j -lt 0) { throw 'параметр ОптовыеПокупатели' }
    $s = $s.Remove($j, $old.Length).Insert($j, ($old -replace '</useRestriction>', "</useRestriction>`n`t`t<valueListAllowed>true</valueListAllowed>"))

    # 8. Параметр «Период» (стандартный период продаж) -> «ПериодПродаж», заголовок «Период продаж» прежний.
    # Имя «Период» СКД связывает с периодом СрезПоследних — его занимает параметр среза цен (п. 9).
    $s = Replace-Once $s "<name>Период</name>" "<name>ПериодПродаж</name>" 'параметр Период'
    $s = Replace-Once $s "<dcscor:parameter>Период</dcscor:parameter>" "<dcscor:parameter>ПериодПродаж</dcscor:parameter>" 'вариант: Период'
    $n = ([regex]::Matches($s, '&amp;Период\.')).Count
    if ($n -ne 2) { throw "выражения с &Период.: $n" }
    $s = $s.Replace('&amp;Период.', '&amp;ПериодПродаж.')

    # 9. Дата розничной цены: ДатаРозничнойЦены — в настройках (не задана — текущая цена).
    # Период — дата среза цен (СрезПоследних(&Период, ...)), скрыт и вычисляется. Имя именно «Период»: под другим
    # именем СКД сама добавляет в настройки параметр «Период» периода среза, и он подменяет дату цены.
    $pd ="`t<parameter>`n`t`t<name>ДатаРозничнойЦены</name>`n" + (Title 'Дата розничной цены' "`t`t") + "`n" +
        "`t`t<valueType>`n`t`t`t<v8:Type>xs:dateTime</v8:Type>`n`t`t`t<v8:DateQualifiers>`n`t`t`t`t<v8:DateFractions>Date</v8:DateFractions>`n`t`t`t</v8:DateQualifiers>`n`t`t</valueType>`n" +
        "`t`t<value xsi:type=`"xs:dateTime`">0001-01-01T00:00:00</value>`n`t`t<useRestriction>false</useRestriction>`n`t</parameter>`n" +
        "`t<parameter>`n`t`t<name>Период</name>`n" + (Title 'Дата среза цен' "`t`t") + "`n" +
        "`t`t<valueType>`n`t`t`t<v8:Type>xs:dateTime</v8:Type>`n`t`t`t<v8:DateQualifiers>`n`t`t`t`t<v8:DateFractions>DateTime</v8:DateFractions>`n`t`t`t</v8:DateQualifiers>`n`t`t</valueType>`n" +
        # ДатаРозничнойЦены выключена — СКД выражение не вычисляет и берёт значение по умолчанию: 31.12.3999 (текущая цена)
        "`t`t<value xsi:type=`"xs:dateTime`">3999-12-31T23:59:59</value>`n`t`t<useRestriction>true</useRestriction>`n" +
        "`t`t<expression>" + (Esc 'ВЫБОР КОГДА &ДатаРозничнойЦены > ДАТАВРЕМЯ(1, 1, 1) ТОГДА КонецПериода(&ДатаРозничнойЦены, "День") ИНАЧЕ ДАТАВРЕМЯ(3999, 12, 31, 23, 59, 59) КОНЕЦ') + "</expression>`n`t</parameter>`n"
    $s = Replace-Once $s "`t</parameter>`n`t<settingsVariant>" ("`t</parameter>`n" + $pd + "`t<settingsVariant>") 'параметр ДатаРозничнойЦены'
    # в варианте — выключен: отчёт показывает текущую цену, пока пользователь не включит и не задаст дату
    $vp = "`t`t`t`t<dcscor:item xsi:type=`"dcsset:SettingsParameterValue`">`n`t`t`t`t`t<dcscor:use>false</dcscor:use>`n`t`t`t`t`t<dcscor:parameter>ДатаРозничнойЦены</dcscor:parameter>`n`t`t`t`t`t<dcscor:value xsi:type=`"xs:dateTime`">0001-01-01T00:00:00</dcscor:value>`n`t`t`t`t</dcscor:item>`n"
    $s = Replace-Once $s "`t`t`t</dcsset:dataParameters>" ($vp + "`t`t`t</dcsset:dataParameters>") 'вариант: ДатаРозничнойЦены'

    [xml]$null = $s   # проверка корректности XML
    return $s
}
