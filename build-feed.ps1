# Builds a ChatGPT product feed (CSV) from the public product pages of topgal.bg.
# Spec: https://developers.openai.com/commerce/specs/file-upload/products
# Runs on Windows PowerShell 5.1 and PowerShell 7 (GitHub Actions).
# If something looks wrong (too few products, too many errors) it exits with an
# error and leaves the previous feed file untouched.

param(
    [string]$Site = 'https://topgal.bg',
    [string]$Out = 'topgal-feed.csv',
    [string]$SellerName = 'Topgal.bg',
    [string]$Country = 'BG',
    [int]$MinRows = 50,          # never publish fewer products than this
    [double]$MinRatio = 0.7,     # never publish less than 70% of the previous feed
    [double]$MaxErrorRate = 0.1, # stop if more than 10% of pages fail to load
    [int]$DelayMs = 300,         # pause between requests, to go easy on the shop
    [int]$Limit = 0              # for testing: only read the first N pages
)

$ErrorActionPreference = 'Stop'
$inv = [Globalization.CultureInfo]::InvariantCulture

Add-Type -AssemblyName System.Net.Http
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$handler = New-Object System.Net.Http.HttpClientHandler
$handler.AutomaticDecompression = [Net.DecompressionMethods]::GZip -bor [Net.DecompressionMethods]::Deflate
$client = New-Object System.Net.Http.HttpClient($handler)
$client.Timeout = [TimeSpan]::FromSeconds(30)
$client.DefaultRequestHeaders.UserAgent.ParseAdd('topgal-chatgpt-feed/1.0')

function Get-Page([string]$Url) {
    for ($try = 1; $try -le 3; $try++) {
        try {
            $resp = $client.GetAsync($Url).GetAwaiter().GetResult()
            if ([int]$resp.StatusCode -eq 404 -or [int]$resp.StatusCode -eq 410) { return $null }
            if (-not $resp.IsSuccessStatusCode) { throw "HTTP $([int]$resp.StatusCode)" }
            $bytes = $resp.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult()
            return [Text.Encoding]::UTF8.GetString($bytes)
        } catch {
            if ($try -eq 3) { throw "$Url : $($_.Exception.Message)" }
            Start-Sleep -Seconds (3 * $try)
        }
    }
}

function Get-Meta([string]$Html, [string]$Attr, [string]$Name) {
    $m = [regex]::Match($Html, '<meta\s+' + $Attr + '="' + [regex]::Escape($Name) + '"\s+content="([^"]*)"')
    if ($m.Success) { return (Format-Text $m.Groups[1].Value) }
    return ''
}

function Format-Text([string]$Text) {
    if (-not $Text) { return '' }
    $t = [Net.WebUtility]::HtmlDecode($Text)
    $t = [regex]::Replace($t, '<[^>]+>', ' ')
    return ([regex]::Replace($t, '\s+', ' ')).Trim()
}

function Test-Gtin([string]$Code) {
    if ($Code -notmatch '^(\d{8}|\d{12}|\d{13}|\d{14})$') { return $false }
    $digits = $Code.ToCharArray() | ForEach-Object { [int][string]$_ }
    $n = $digits.Count; $sum = 0
    for ($i = 0; $i -lt $n - 1; $i++) {
        $weight = if ((($n - 2 - $i) % 2) -eq 0) { 3 } else { 1 }
        $sum += $digits[$i] * $weight
    }
    return ((10 - ($sum % 10)) % 10) -eq $digits[$n - 1]
}

function Get-AbsoluteUrl([string]$Url) {
    if (-not $Url) { return '' }
    if ($Url -match '^https?://') { return $Url }
    return $Site.TrimEnd('/') + '/' + $Url.TrimStart('/')
}

function ConvertTo-Product([string]$PageUrl, [string]$Html) {
    $ld = $null
    foreach ($m in [regex]::Matches($Html, '(?s)<script[^>]*application/ld\+json[^>]*>(.*?)</script>')) {
        try { $json = $m.Groups[1].Value | ConvertFrom-Json } catch { continue }
        foreach ($o in @($json)) { if ($o.'@type' -eq 'Product') { $ld = $o } }
    }
    if (-not $ld) { return $null }

    $offer = @($ld.offers)[0]
    # Products shown without a price cannot be ordered and price is required.
    if (-not $offer -or -not $offer.price) { $script:noPrice++; return $null }
    $price = [decimal]::Parse([string]$offer.price, $inv)
    if ($price -le 0) { return $null }
    $currency = ([string]$offer.priceCurrency).ToUpperInvariant()
    if ($currency -notmatch '^[A-Z]{3}$') { return $null }

    # The page is orderable only when the add-to-cart button is shown.
    # When the two signals disagree we say out_of_stock rather than promise stock.
    $canOrder = $Html -match 'id="addToCartBtn"'
    $schema = [string]$offer.availability
    $availability = 'out_of_stock'
    if ($canOrder) {
        if ($schema -match 'InStock$') { $availability = 'in_stock' }
        elseif ($schema -match 'PreOrder$') { $availability = 'pre_order' }
        elseif ($schema -match 'BackOrder$') { $availability = 'backorder' }
    }

    $canonical = [regex]::Match($Html, '<link rel="canonical" href="([^"]+)"').Groups[1].Value
    $url = if ($canonical) { $canonical } else { $PageUrl }

    $description = Get-Meta $Html 'property' 'og:description'
    if (-not $description) { $description = Get-Meta $Html 'name' 'description' }
    if (-not $description) { $description = Format-Text ([string]$ld.description) }
    $title = Format-Text ([string]$ld.name)
    if (-not $description) { $description = $title }
    if ($description.Length -gt 5000) { $description = $description.Substring(0, 5000) }

    $image = Get-AbsoluteUrl (Get-Meta $Html 'property' 'og:image')
    if (-not $image) { $image = Get-AbsoluteUrl ([string](@($ld.image)[0])) }

    $brand = $ld.brand
    if ($brand -and $brand.PSObject.Properties['name']) { $brand = $brand.name }
    $brand = Format-Text ([string]$brand)
    if (-not $brand) { $brand = 'Topgal' }

    $gtin = [regex]::Match($Html, 'EAN(?:\s|&nbsp;|:)*(\d{8,14})').Groups[1].Value
    if (-not (Test-Gtin $gtin)) { $gtin = '' }

    $condition = switch -regex ([string]$ld.itemCondition) {
        'NewCondition$' { 'new' } 'UsedCondition$' { 'used' } 'RefurbishedCondition$' { 'refurbished' } default { '' }
    }

    $slug = [IO.Path]::GetFileNameWithoutExtension(([Uri]$url).AbsolutePath)
    $id = ([regex]::Replace((Format-Text ([string]$ld.sku)), '\s+', '-')).Trim('-')
    if (-not $id) { $id = $slug }

    if (-not $title -or -not $image) { return $null }

    return [ordered]@{
        item_id = $id; title = $title; description = $description; url = $url
        brand = $brand; seller_name = $SellerName; image_url = $image
        availability = $availability
        price = $price.ToString('0.00', $inv) + ' ' + $currency
        target_countries = $Country; store_country = $Country
        gtin = $gtin; condition = $condition; _slug = $slug
    }
}

function ConvertTo-CsvCell([string]$Value) {
    if ($null -eq $Value) { $Value = '' }
    return '"' + $Value.Replace('"', '""') + '"'
}

# 1. Product list from the sitemap
$sitemap = Get-Page "$($Site.TrimEnd('/'))/sitemap.xml"
if (-not $sitemap) { throw 'sitemap.xml not found' }
$host_ = ([Uri]$Site).Host
$urls = [regex]::Matches($sitemap, '<loc>\s*([^<]+?)\s*</loc>') |
    ForEach-Object { [Net.WebUtility]::HtmlDecode($_.Groups[1].Value) } |
    Where-Object { $_ -match '\.html$' -and ([Uri]$_).Host -eq $host_ } |
    Select-Object -Unique
if ($Limit -gt 0) { $urls = $urls | Select-Object -First $Limit }
Write-Host "Pages in sitemap: $(@($urls).Count)"

# 2. Read every page and keep the product pages
$products = New-Object System.Collections.Generic.List[object]
$errors = New-Object System.Collections.Generic.List[string]
$seenUrl = @{}
$script:noPrice = 0
foreach ($u in $urls) {
    try {
        $html = Get-Page $u
        if ($html) {
            $p = ConvertTo-Product $u $html
            if ($p -and -not $seenUrl.ContainsKey($p.url)) { $seenUrl[$p.url] = $true; $products.Add($p) }
        }
    } catch { $errors.Add($_.Exception.Message) }
    Start-Sleep -Milliseconds $DelayMs
}

# 3. Unique item_id: a repeated SKU gets the page name appended
$seenId = @{}
foreach ($p in $products) {
    if ($seenId.ContainsKey($p.item_id)) { $p.item_id = "$($p.item_id)-$($p._slug)" }
    $seenId[$p.item_id] = $true
}

# An EAN shown on two different products is a data error on the site:
# leave it out on both rather than send a wrong identifier.
$dupGtin = $products | Where-Object { $_.gtin } | Group-Object { $_.gtin } | Where-Object { $_.Count -gt 1 }
foreach ($g in $dupGtin) {
    Write-Host "  same EAN $($g.Name) on: $(($g.Group | ForEach-Object { $_.item_id }) -join ', ')"
    foreach ($p in $g.Group) { $p.gtin = '' }
}

# 4. Safety checks before replacing the published file
$total = @($urls).Count
Write-Host "Products: $($products.Count)  Without price (skipped): $script:noPrice  Page errors: $($errors.Count)"
$errors | Select-Object -First 10 | ForEach-Object { Write-Host "  error: $_" }
if ($total -gt 0 -and ($errors.Count / $total) -gt $MaxErrorRate) { throw "Too many page errors ($($errors.Count) of $total). Feed not updated." }
if ($products.Count -lt $MinRows) { throw "Only $($products.Count) products found (minimum $MinRows). Feed not updated." }
if (Test-Path $Out) {
    $previous = @(Get-Content $Out -Encoding UTF8 | Where-Object { $_ -match '^"' }).Count - 1
    if ($previous -gt 0 -and $products.Count -lt [math]::Floor($previous * $MinRatio)) {
        throw "Only $($products.Count) products, previous feed had $previous. Feed not updated."
    }
}

# 5. Write the CSV (UTF-8 without BOM), then swap it in
$columns = 'item_id', 'title', 'description', 'url', 'brand', 'seller_name', 'image_url', 'availability', 'price', 'target_countries', 'store_country', 'gtin', 'condition'
$sb = New-Object System.Text.StringBuilder
[void]$sb.Append((($columns | ForEach-Object { ConvertTo-CsvCell $_ }) -join ',')).Append("`n")
foreach ($p in $products) {
    [void]$sb.Append((($columns | ForEach-Object { ConvertTo-CsvCell $p[$_] }) -join ',')).Append("`n")
}
$outPath = [IO.Path]::GetFullPath((Join-Path (Get-Location).Path $Out))
$tmp = "$outPath.tmp"
[IO.File]::WriteAllText($tmp, $sb.ToString(), (New-Object Text.UTF8Encoding($false)))
Move-Item -Path $tmp -Destination $outPath -Force

$byAvailability = $products | Group-Object { $_.availability } | ForEach-Object { "$($_.Name): $($_.Count)" }
$summary = "Feed updated: $($products.Count) products ($($byAvailability -join ', ')); without EAN: $(@($products | Where-Object { -not $_.gtin }).Count)"
Write-Host $summary
if ($env:GITHUB_STEP_SUMMARY) { Add-Content -Path $env:GITHUB_STEP_SUMMARY -Value $summary -Encoding UTF8 }
