# Генерує YML-фід для Prom.ua з фіду Хорошопу (формат Rozetka):
# групує розміри однієї моделі через group_id, додає vendorCode та «Розмір».
# Використання: pwsh -File make-feed.ps1 -Out prom.xml
param(
    [string]$Out = "prom.xml",
    [string]$Source = "https://podkradylin.com/marketplace-integration/rozetka-feed/169b0ec3e0db8ce7e026b4eaa1b95333"
)
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$sizeNames = @('Розмір', 'Размер')

# Завантажуємо фід (з повторами)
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
$offers = $doc.SelectNodes('/yml_catalog/shop/offers/offer')
if ($offers.Count -lt 10) { throw "У фіді лише $($offers.Count) товарів — щось не так, фід не оновлюю" }

function Get-Size($offer, [string]$id) {
    foreach ($p in $offer.SelectNodes('param')) {
        $v = $p.InnerText.Trim()
        if ($sizeNames -contains $p.GetAttribute('name') -and $v) { return $v }
    }
    # запасний варіант: розмір у кінці артикулу, напр. "СПШЧ-M (ж)" або "0031-41"
    if ($id -match '-(XXL|XL|XS-S|XS|S-M|M-L|L-XL|S|M|L|\d{2}(?:\.5)?)(?= \(|$)') { return $Matches[1] }
    return ''
}

function Get-GroupKey([string]$id, [string]$size) {
    if (-not $size) { return $id }
    $i = $id.LastIndexOf("-$size")
    if ($i -lt 0) { return $id }
    return $id.Remove($i, $size.Length + 1)
}

# стабільний числовий id групи (Prom очікує число)
function Get-Hash([string]$s) {
    [long]$h = 0
    foreach ($c in $s.ToCharArray()) { $h = ($h * 31 + [int]$c) % 2000000000 }
    return $h + 1
}

$groups = @{}
foreach ($o in $offers) {
    $id = $o.GetAttribute('id')
    $size = Get-Size $o $id
    $key = Get-GroupKey $id $size
    $o.SetAttribute('group_id', [string](Get-Hash $key))
    $o.SetAttribute('selling_type', 'r')   # роздріб
    # ціна = ціна сайту (price + price_old); price_promo — акція лише для Rozetka, прибираємо
    $pp = $o.SelectSingleNode('price_promo'); if ($pp) { [void]$o.RemoveChild($pp) }
    $groups[$key] = 1 + [int]$groups[$key]

    if (-not $o.SelectSingleNode('vendorCode')) {
        $vc = $doc.CreateElement('vendorCode'); $vc.InnerText = $id
        [void]$o.AppendChild($vc)
    }
    $hasSize = $false
    foreach ($p in $o.SelectNodes('param')) {
        if ($sizeNames -contains $p.GetAttribute('name') -and $p.InnerText.Trim()) { $hasSize = $true }
    }
    if ($size -and -not $hasSize) {
        $pe = $doc.CreateElement('param'); $pe.SetAttribute('name', 'Розмір'); $pe.InnerText = $size
        [void]$o.AppendChild($pe)
    }
}

$settings = New-Object System.Xml.XmlWriterSettings
$settings.Encoding = New-Object System.Text.UTF8Encoding($false)
$settings.Indent = $false
$path = Join-Path (Get-Location) $Out
$w = [System.Xml.XmlWriter]::Create($path, $settings)
$doc.Save($w); $w.Close()

$multi = @($groups.Values | Where-Object { $_ -gt 1 }).Count
Write-Output "Готово: $($offers.Count) позицій → $($groups.Count) моделей (з кількома розмірами: $multi)"
