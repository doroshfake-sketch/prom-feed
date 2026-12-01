# Генерує YML-фід для Prom.ua з фіду Хорошопу (формат Rozetka):
# - розміри однієї моделі -> різновиди (group_id), розмір береться з кінця артикулу
#   (взуття: «Розмір чоловічого/жіночого взуття», одяг: «Міжнародний розмір»);
# - характеристики перекладені на значення словника Prom і однакові для всіх розмірів моделі;
# - пошукові запити keywords / keywords_ua;
# - точна категорія маркетплейсу (portal_id) для кожного розділу сайту.
# Використання: pwsh -File make-feed.ps1 -Out prom.xml
param(
    [string]$Out = "prom.xml",
    [string]$Source = "https://podkradylin.com/marketplace-integration/rozetka-feed/169b0ec3e0db8ce7e026b4eaa1b95333"
)
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

# ---------- Розділи сайту -> категорія Prom + слова для запитів ----------
# kind: shoe / cloth; g: m / w; ua/ru: назва типу (як у запиті); num: pl (множина) / sg
$cats = @{
    '6906'  = @{ portal = 35703;   kind = 'shoe';  g = 'w'; ua = 'лофери';            ru = 'лоферы';             num = 'pl'; vid = '' }
    '6914'  = @{ portal = 3220404; kind = 'shoe';  g = 'w'; ua = 'черевики';          ru = 'ботинки';            num = 'pl'; vid = '' }
    '6936'  = @{ portal = 3220713; kind = 'shoe';  g = 'w'; ua = 'кеди';              ru = 'кеды';               num = 'pl'; vid = 'Кеди' }
    '6945'  = @{ portal = 3220713; kind = 'shoe';  g = 'w'; ua = 'кросівки';          ru = 'кроссовки';          num = 'pl'; vid = 'Кросівки' }
    '6984'  = @{ portal = 303;     kind = 'cloth'; g = 'w'; ua = 'світшот';           ru = 'свитшот';            num = 'sg'; vid = 'Світшот' }
    '6988'  = @{ portal = 30107;   kind = 'cloth'; g = 'w'; ua = 'спортивний костюм'; ru = 'спортивный костюм';  num = 'sg'; vid = '' }
    '6994'  = @{ portal = 30113;   kind = 'cloth'; g = 'w'; ua = 'спортивні штани';   ru = 'спортивные штаны';   num = 'pl'; vid = '' }
    '7004'  = @{ portal = 315;     kind = 'cloth'; g = 'w'; ua = 'футболка';          ru = 'футболка';           num = 'sg'; vid = '' }
    '7007'  = @{ portal = 303;     kind = 'cloth'; g = 'w'; ua = 'худі';              ru = 'худи';               num = 'sg'; vid = 'Худі' }
    '7010'  = @{ portal = 35702;   kind = 'shoe';  g = 'w'; ua = 'шльопанці';         ru = 'шлепанцы';           num = 'pl'; vid = '' }
    '8338'  = @{ portal = 35501;   kind = 'cloth'; g = 'm'; ua = 'штани';             ru = 'штаны';              num = 'pl'; vid = '' }
    '8358'  = @{ portal = 3220713; kind = 'shoe';  g = 'm'; ua = 'кеди';              ru = 'кеды';               num = 'pl'; vid = 'Кеди' }
    '8366'  = @{ portal = 3220713; kind = 'shoe';  g = 'm'; ua = 'кросівки';          ru = 'кроссовки';          num = 'pl'; vid = 'Кросівки' }
    '8390'  = @{ portal = 3220413; kind = 'shoe';  g = 'm'; ua = 'черевики';          ru = 'ботинки';            num = 'pl'; vid = '' }
    '8395'  = @{ portal = 30107;   kind = 'cloth'; g = 'm'; ua = 'спортивний костюм'; ru = 'спортивный костюм';  num = 'sg'; vid = '' }
    '8406'  = @{ portal = 30503;   kind = 'cloth'; g = 'm'; ua = 'худі';              ru = 'худи';               num = 'sg'; vid = 'Худі' }
    '8407'  = @{ portal = 32205;   kind = 'shoe';  g = 'm'; ua = 'шльопанці';         ru = 'шлепанцы';           num = 'pl'; vid = '' }
    '9687'  = @{ portal = 380601;  kind = 'bag';   g = '';  ua = 'рюкзак';            ru = 'рюкзак';             num = 'sg'; vid = '' }
    '10281' = @{ portal = 152403;  kind = 'bag';   g = 'w'; ua = 'сумка';             ru = 'сумка';              num = 'sg'; vid = '' }
    '10684' = @{ portal = 3220416; kind = 'shoe';  g = 'w'; ua = 'уггі';              ru = 'угги';               num = 'pl'; vid = '' }
}

# ---------- Словники: значення фіду -> значення Prom ----------
$colorMap = [ordered]@{
    'бежево-черн' = 'Бежевий'; 'темно-сер' = 'Сірий'; 'черн' = 'Чорний'; 'чорн' = 'Чорний'; 'бел' = 'Білий'; 'біл' = 'Білий'
    'сер' = 'Сірий'; 'сір' = 'Сірий'; 'беж' = 'Бежевий'; 'зел' = 'Зелений'; 'хаки' = 'Хакі'; 'хакі' = 'Хакі'
    'корич' = 'Коричневий'; 'син' = 'Синій'; 'голуб' = 'Блакитний'; 'красн' = 'Червоний'; 'червон' = 'Червоний'
    'розов' = 'Рожевий'; 'рожев' = 'Рожевий'; 'олив' = 'Оливковий'; 'молоч' = 'Молочний'; 'бордо' = 'Бордовий'
}
# прикметник кольору для запитів: [множина ua, множина ru, однина ua, однина ru]
$colorWords = @{
    'Чорний' = @('чорні','черные','чорний','черный'); 'Білий' = @('білі','белые','білий','белый')
    'Сірий' = @('сірі','серые','сірий','серый'); 'Бежевий' = @('бежеві','бежевые','бежевий','бежевый')
    'Зелений' = @('зелені','зеленые','зелений','зеленый'); 'Хакі' = @('хакі','хаки','хакі','хаки')
    'Коричневий' = @('коричневі','коричневые','коричневий','коричневый'); 'Синій' = @('сині','синие','синій','синий')
    'Блакитний' = @('блакитні','голубые','блакитний','голубой'); 'Червоний' = @('червоні','красные','червоний','красный')
    'Рожевий' = @('рожеві','розовые','рожевий','розовый'); 'Оливковий' = @('оливкові','оливковые','оливковий','оливковый')
    'Молочний' = @('молочні','молочные','молочний','молочный'); 'Бордовий' = @('бордові','бордовые','бордовий','бордовый')
}
$upperMap = [ordered]@{
    'натуральна замша' = 'Натуральна замша'; 'натуральная кожа' = 'Натуральна шкіра'; 'искусственная кожа' = 'Штучна шкіра'
    'искусственный нубук' = 'Штучний нубук'; 'замша' = 'Замша'; 'кожа' = 'Натуральна шкіра'; 'текстиль' = 'Текстиль'
    'мембрана' = 'Текстиль'; 'сетка' = 'Сітка'; 'нубук' = 'Нубук'
}
$soleMap = [ordered]@{
    'eva' = 'ЕВА'; 'пена' = 'Піна'; 'полиуретан' = 'Поліуретан'; 'комбинир' = 'Комбінований'; 'резина' = 'Гума'
    'гума' = 'Гума'; 'поливинилхлорид' = 'ПВХ'; 'тпр' = 'ТПР'
}
$liningMap = [ordered]@{
    'искусственный мех' = 'Штучне хутро'; 'штучне хутро' = 'Штучне хутро'; 'натуральная кожа' = 'Натуральна шкіра'
    'искусственная кожа' = 'Штучна шкіра'; 'флис' = 'Фліс'; 'текстиль' = 'Текстиль'; 'термомембрана' = 'Термопрокладка'
}
$fabricMap = [ordered]@{ 'флис' = 'Фліс'; 'хлопок' = 'Бавовна'; 'трехнитка' = 'Тринитка'; 'полиэстер' = 'Поліестер' }
$styleMap = [ordered]@{ 'повседнев' = 'Повсякденний'; 'спортив' = 'Спортивний'; 'классич' = 'Класичний' }

function Find-Map($map, [string]$text) {
    $t = $text.ToLowerInvariant()
    foreach ($k in $map.Keys) { if ($t.Contains($k)) { return $map[$k] } }
    return $null
}
function Get-Season([string]$s) {
    $t = $s.ToLowerInvariant()
    $euro = $t -match 'врозим'
    $winter = ($t -match 'зимн') -or ($t -match '(^|[\s,])зима')
    $summer = $t -match 'лет|літ'
    $demi = $t -match 'деміс|демис|весна/осінь|осен|весенн'
    if (($winter -or $euro) -and $summer) { return 'Всесезонний' }
    if ($winter -and $demi) { return 'Осінь/Зима' }
    if ($winter) { return 'Зима' }
    if ($euro) { return 'Еврозима' }
    if ($summer -and $demi) { return 'Весна/Літо' }
    if ($summer) { return 'Літо' }
    if ($demi) { return 'Демісезон' }
    return $null
}

# ---------- Завантаження фіду ----------
$raw = $null
for ($try = 1; $try -le 5; $try++) {
    try {
        $resp = Invoke-WebRequest -Uri $Source -UseBasicParsing -TimeoutSec 120
        $raw = [Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray())
        break
    } catch {
        if ($try -eq 5) { throw }
        Start-Sleep -Seconds (10 * $try)
    }
}
$doc = New-Object System.Xml.XmlDocument
$doc.PreserveWhitespace = $false
$doc.XmlResolver = $null   # не тягнути DTD з DOCTYPE
$doc.LoadXml($raw)
if ($doc.DocumentType) { [void]$doc.RemoveChild($doc.DocumentType) }
$offers = @($doc.SelectNodes('/yml_catalog/shop/offers/offer'))
if ($offers.Count -lt 10) { throw "У фіді лише $($offers.Count) товарів — щось не так, фід не оновлюю" }

# категорії сайту -> portal_id
foreach ($c in $doc.SelectNodes('/yml_catalog/shop/categories/category')) {
    $ci = $cats[$c.GetAttribute('id')]
    if ($ci) { $c.SetAttribute('portal_id', [string]$ci.portal) }
}

$sizeRe = '-(XS-S|S-M|M-L|L-XL|XXL|XL|XS|S|M|L|\d{2}(?:[.,]5)?)(?= \(|$)'
function Get-ParamText($o, [string[]]$names) {
    foreach ($p in $o.SelectNodes('param')) {
        if ($names -contains $p.GetAttribute('name')) { $v = $p.InnerText.Trim(); if ($v) { return $v } }
    }
    return ''
}
# стабільний числовий id групи (Prom: 1..999999999)
function Get-Hash([string]$s) {
    [long]$h = 0
    foreach ($ch in $s.ToCharArray()) { $h = ($h * 31 + [int]$ch) % 999999990 }
    return $h + 1
}
function Add-Param($o, [string]$name, [string]$value) {
    if (-not $value) { return }
    $pe = $doc.CreateElement('param'); $pe.SetAttribute('name', $name); $pe.InnerText = $value
    [void]$o.AppendChild($pe)
}
function Set-Text($o, [string]$tag, [string]$value) {
    $n = $o.SelectSingleNode($tag)
    if (-not $n) { $n = $doc.CreateElement($tag); [void]$o.AppendChild($n) }
    $n.InnerText = $value
}

# ---------- 1) розмір і ключ моделі ----------
$info = @{}
foreach ($o in $offers) {
    $id = $o.GetAttribute('id')
    $size = ''; $key = $id
    if ($id -match $sizeRe) {
        $size = $Matches[1]
        $i = $id.LastIndexOf('-' + $size)
        $key = $id.Remove($i, $size.Length + 1)
    } else {
        $size = Get-ParamText $o @('Розмір', 'Размер')
    }
    $info[$id] = @{ size = $size; key = ($o.SelectSingleNode('categoryId').InnerText + '|' + $key) }
}

# ---------- 2) характеристики основного товару моделі ----------
$groupAttrs = @{}   # key -> впорядкований список [name,value]
$groupKw = @{}
foreach ($o in $offers) {
    $id = $o.GetAttribute('id'); $key = $info[$id].key
    if ($groupAttrs.ContainsKey($key)) { continue }
    $ci = $cats[$o.SelectSingleNode('categoryId').InnerText]
    $nameUa = [string]$o.SelectSingleNode('name_ua').InnerText
    $a = New-Object System.Collections.Generic.List[object]
    $add = { param($n, $v) if ($v) { $a.Add(@($n, $v)) } }

    $colorSrc = Get-ParamText $o @('Колір', 'Цвет')
    $color = if ($colorSrc) { Find-Map $colorMap $colorSrc } else { Find-Map $colorMap $nameUa }
    & $add 'Колір' $color
    & $add 'Стан' 'Новий'
    if ($ci) {
        if ($ci.g -eq 'm') { & $add 'Стать' 'Чоловіча' } elseif ($ci.g -eq 'w') { & $add 'Стать' 'Жіноча' }
    }
    $season = Get-Season (Get-ParamText $o @('Сезон'))
    if ($ci -and $ci.kind -eq 'shoe') {
        & $add 'Вікова група' 'Доросла'
        if ($ci.vid) { & $add 'Вид взуття' $ci.vid }
        & $add 'Сезон' $season
        $up = Get-ParamText $o @('Матеріал верху', 'Материал верха'); if ($up) { & $add 'Матеріал верху' (Find-Map $upperMap $up) }
        $so = Get-ParamText $o @('Матеріал підошви', 'Материал подошвы'); if ($so) { & $add 'Матеріал підошви' (Find-Map $soleMap $so) }
        $li = Get-ParamText $o @('Матеріал підкладки', 'Материал подкладки'); if ($li) { & $add 'Матеріал підкладки' (Find-Map $liningMap $li) }
        $cl = Get-ParamText $o @('Застібка', 'Застежка')
        if ($cl -match 'шнур') { & $add 'Застібка' 'Шнурівка' } elseif ($cl -match 'липуч') { & $add 'Застібка' 'Липучка' } elseif ($cl -match 'молни|блискав') { & $add 'Застібка' 'Блискавка' }
        $st = Get-ParamText $o @('Стиль взуття', 'Стиль'); if ($st) { & $add 'Стиль' (Find-Map $styleMap $st) }
    } elseif ($ci -and $ci.kind -eq 'cloth') {
        if ($ci.vid) { & $add 'Вид толстовок' $ci.vid }
        $mat = Get-ParamText $o @('Материал', 'Матеріал')
        $fab = $null
        if ($nameUa -match 'фліс') { $fab = if ($mat -match 'Трехнитка') { 'Трехнитка з начосом (на флісі)' } else { 'Фліс' } }
        elseif ($mat) { $fab = Find-Map $fabricMap $mat }
        & $add 'Тип тканини' $fab
        if ($mat) {
            $sk = ($mat -split ',' | ForEach-Object { Find-Map $fabricMap $_ } | Where-Object { $_ } | Select-Object -Unique) -join ', '
            & $add 'Склад' $sk
        }
        if ($nameUa -match 'фліс') { & $add 'Вид утеплювача' 'Фліс' }
    }
    $groupAttrs[$key] = $a

    # ---------- пошукові запити ----------
    if ($ci) {
        $vendor = [string]$o.SelectSingleNode('vendor').InnerText
        if ($vendor -match 'бренд|Без') { $vendor = '' }
        $gUa = ''; $gRu = ''
        if ($ci.g -eq 'm') { $gUa = if ($ci.num -eq 'pl') { 'чоловічі' } else { if ($ci.ua -match 'костюм|світшот') { 'чоловічий' } elseif ($ci.ua -match 'футболка|сумка') { 'чоловіча' } else { 'чоловіче' } }; $gRu = if ($ci.num -eq 'pl') { 'мужские' } else { if ($ci.ru -match 'футболка|сумка') { 'мужская' } else { 'мужской' } } }
        if ($ci.g -eq 'w') { $gUa = if ($ci.num -eq 'pl') { 'жіночі' } else { if ($ci.ua -match 'костюм|світшот') { 'жіночий' } elseif ($ci.ua -match 'футболка|сумка') { 'жіноча' } else { 'жіноче' } }; $gRu = if ($ci.num -eq 'pl') { 'женские' } else { if ($ci.ru -match 'футболка|сумка') { 'женская' } else { 'женский' } } }
        $cw = if ($color) { $colorWords[$color] } else { $null }
        $cUa = ''; $cRu = ''
        if ($cw) { if ($ci.num -eq 'pl') { $cUa = $cw[0]; $cRu = $cw[1] } else { $cUa = $cw[2]; $cRu = $cw[3] } }
        $ua = New-Object System.Collections.Generic.List[string]; $ru = New-Object System.Collections.Generic.List[string]
        $ua.Add("$($ci.ua) $gUa"); $ua.Add("$gUa $($ci.ua)"); $ru.Add("$($ci.ru) $gRu"); $ru.Add("$gRu $($ci.ru)")
        if ($cUa) { $ua.Add("$($ci.ua) $gUa $cUa"); $ua.Add("$cUa $($ci.ua)"); $ru.Add("$($ci.ru) $gRu $cRu"); $ru.Add("$cRu $($ci.ru)") }
        if ($vendor) { $ua.Add("$($ci.ua) $vendor"); $ua.Add("$($ci.ua) $vendor $gUa"); $ru.Add("$($ci.ru) $vendor"); $ru.Add("$($ci.ru) $vendor $gRu") }
        $ua.Add("купити $($ci.ua) $gUa"); $ru.Add("купить $($ci.ru) $gRu")
        if ($ci.kind -eq 'shoe') {
            if ($ci.g -eq 'm') { $ua.Add('взуття чоловіче'); $ru.Add('обувь мужская') } elseif ($ci.g -eq 'w') { $ua.Add('взуття жіноче'); $ru.Add('обувь женская') }
            if ($season -match 'Літо') { $ua.Add("літні $($ci.ua)"); $ru.Add("летние $($ci.ru)") }
            elseif ($season -match 'Зима|Еврозима|Осінь/Зима') { $ua.Add("зимові $($ci.ua)"); $ua.Add("теплі $($ci.ua) $gUa"); $ru.Add("зимние $($ci.ru)"); $ru.Add("теплые $($ci.ru) $gRu") }
            elseif ($season) { $ua.Add("демісезонні $($ci.ua)"); $ru.Add("демисезонные $($ci.ru)") }
            $up = Get-ParamText $o @('Матеріал верху', 'Материал верха')
            if ($up -match 'кож|шкір') { $ua.Add("шкіряні $($ci.ua)"); $ru.Add("кожаные $($ci.ru)") }
            if ($up -match 'замш') { $ua.Add("замшеві $($ci.ua)"); $ru.Add("замшевые $($ci.ru)") }
            if ($up -match 'текстиль|мембран|сетк') { $ua.Add("текстильні $($ci.ua)"); $ru.Add("текстильные $($ci.ru)") }
            $ua.Add("$($ci.ua) на шнурівці"); $ru.Add("$($ci.ru) на шнуровке")
            $ua.Add("$($ci.ua) $gUa недорого"); $ru.Add("$($ci.ru) $gRu недорого")
        } else {
            $ua.Add("одяг $(if ($ci.g -eq 'm') { 'чоловічий' } else { 'жіночий' })"); $ru.Add("одежда $(if ($ci.g -eq 'm') { 'мужская' } else { 'женская' })")
            if ($nameUa -match 'фліс') { $ua.Add("$($ci.ua) на флісі"); $ua.Add("теплий $($ci.ua)"); $ru.Add("$($ci.ru) на флисе"); $ru.Add("теплый $($ci.ru)") }
            if ($vendor -eq 'Podkradylin') { $ua.Add("$($ci.ua) Podkradylin"); $ru.Add("$($ci.ru) Podkradylin") }
            $ua.Add("$($ci.ua) $gUa недорого"); $ru.Add("$($ci.ru) $gRu недорого")
        }
        $clean = { param($l) (($l | ForEach-Object { ($_ -replace '\s+', ' ').Trim().ToLowerInvariant() } | Where-Object { $_ } | Select-Object -Unique) -join ', ') }
        $groupKw[$key] = @((& $clean $ua), (& $clean $ru))
    }
}

# ---------- 3) запис у товари ----------
$groupCount = @{}
foreach ($o in $offers) {
    $id = $o.GetAttribute('id'); $inf = $info[$id]; $key = $inf.key
    $ci = $cats[$o.SelectSingleNode('categoryId').InnerText]
    $groupCount[$key] = 1 + [int]$groupCount[$key]

    $o.SetAttribute('group_id', [string](Get-Hash $key))
    $o.SetAttribute('selling_type', 'r')
    # ціна = ціна сайту (price + price_old); price_promo — акція лише для Rozetka
    $pp = $o.SelectSingleNode('price_promo'); if ($pp) { [void]$o.RemoveChild($pp) }
    if (-not $o.SelectSingleNode('vendorCode')) { Set-Text $o 'vendorCode' $id }
    if ($ci) { Set-Text $o 'portal_category_id' ([string]$ci.portal) }

    # країна виробництва
    $country = Get-ParamText $o @('Країна-виробник товару', 'Страна-производитель товара')
    if ($country -match 'Укра') { Set-Text $o 'country' 'Україна' }

    # прибираємо старі характеристики й пишемо нормалізовані (однакові для всієї моделі)
    foreach ($p in @($o.SelectNodes('param'))) { [void]$o.RemoveChild($p) }
    foreach ($pair in $groupAttrs[$key]) { Add-Param $o $pair[0] $pair[1] }

    # розмір — єдина характеристика, якою відрізняються різновиди
    $size = $inf.size
    if ($size) {
        if ($ci -and $ci.kind -eq 'shoe') {
            $sn = if ($ci.g -eq 'm') { 'Розмір чоловічого взуття' } else { 'Розмір жіночого взуття' }
            Add-Param $o $sn ($size -replace '\.', ',')
        } else {
            $s2 = if ($size -eq 'XXL') { '2XL' } else { $size }
            Add-Param $o 'Міжнародний розмір' $s2
        }
    }

    if ($groupKw.ContainsKey($key)) {
        Set-Text $o 'keywords_ua' $groupKw[$key][0]
        Set-Text $o 'keywords' $groupKw[$key][1]
    }
}

$settings = New-Object System.Xml.XmlWriterSettings
$settings.Encoding = New-Object System.Text.UTF8Encoding($false)
$settings.Indent = $false
$path = Join-Path (Get-Location) $Out
$w = [System.Xml.XmlWriter]::Create($path, $settings)
$doc.Save($w); $w.Close()

$multi = @($groupCount.Values | Where-Object { $_ -gt 1 }).Count
Write-Output "Готово: $($offers.Count) позицій → $($groupCount.Count) моделей (з кількома розмірами: $multi)"
