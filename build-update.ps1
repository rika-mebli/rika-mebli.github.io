<#
  Price / stock update feed for her Prom shop, built from the supplier feed (dropshipping-mebli, drop_rikamebli_update1).
    powershell -File build-update.ps1 -OutFile prom-update.xml
  Why not the supplier link itself: Prom's periodic URL import always runs in full mode («Тільки оновлення» is not
  saved for it), and in full mode a feed without group_id takes the colours out of their cards and brings back
  goods she deleted. This feed fixes both:
  - only goods that are on her Prom now (live in her own Prom YML export) and are linked to a supplier offer
    (update-map.tsv: Prom product id -> supplier offer id, from her Prom export; rebuild it when she adds supplier goods)
  - every offer carries the card id (group_id) the product has on Prom now, card members together, card main first
  - price, stock and «під замовлення N днів» exactly as the supplier gives them; names and codes are her current ones
  - no categories, so the import can never create groups
  Import on Prom: «Ціна» + «Наявність» (+ «Кількість» if wanted), missing goods «Залишити без змін».
#>
param(
  [string]$Supplier = 'https://dropshipping-mebli.com.ua/index.php?route=extension/feed/unixml/drop_rikamebli_update1',
  [string]$Own = $env:OWN_FEED_URL,          # her Prom YML export link (secret); its group filter is dropped here
  [string]$MapFile = (Join-Path $PSScriptRoot 'update-map.tsv'),
  [string]$OutFile = 'prom-update.xml',
  [int]$MinOffers = 1500
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
if (-not $Own) { throw 'No own feed: pass -Own or set OWN_FEED_URL' }
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

function Get-Text([string]$url) {
  for ($try = 1; $try -le 3; $try++) {
    try {
      $r = Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec 300
      $ms = New-Object IO.MemoryStream; $r.RawContentStream.CopyTo($ms)
      return [Text.Encoding]::UTF8.GetString($ms.ToArray())
    } catch { if ($try -eq 3) { throw }; Start-Sleep -Seconds (20 * $try) }
  }
}
function Get-Tag([string]$xml, [string]$tag) { $m = [regex]::Match($xml, "<$tag>([\s\S]*?)</$tag>"); if ($m.Success) { return $m.Groups[1].Value } else { return $null } }

# ---- her Prom: every live product, in her export order (card main first) ----
$ownUrl = $Own
foreach ($k in 'group_ids', 'nested_group_ids', 'product_ids') { $ownUrl = [regex]::Replace($ownUrl, "([?&]$k=)[^&]*", '$1') }
$ownXml = Get-Text $ownUrl
$prom = New-Object System.Collections.Generic.List[object]
foreach ($m in [regex]::Matches($ownXml, '<offer ([^>]*)>([\s\S]*?)</offer>')) {
  $a = $m.Groups[1].Value
  $id = [regex]::Match($a, '\bid="(\d+)"').Groups[1].Value
  $g = [regex]::Match($a, '\bgroup_id="(\d+)"')
  $prom.Add([pscustomobject]@{ id = $id; group = $(if ($g.Success) { $g.Groups[1].Value } else { '' }); body = $m.Groups[2].Value })
}
if ($prom.Count -lt 1000) { throw "her Prom export has only $($prom.Count) offers" }

# ---- supplier ----
$supXml = Get-Text $Supplier
$sup = @{}
foreach ($m in [regex]::Matches($supXml, '<offer ([^>]*)>([\s\S]*?)</offer>')) {
  $a = $m.Groups[1].Value; $b = $m.Groups[2].Value
  $id = [regex]::Match($a, '\bid="([^"]+)"').Groups[1].Value
  $sup[$id] = [pscustomobject]@{ available = [regex]::Match($a, '\bavailable="([^"]*)"').Groups[1].Value; price = Get-Tag $b 'price'; qty = Get-Tag $b 'quantity_in_stock' }
}
if ($sup.Count -lt 1000) { throw "supplier feed has only $($sup.Count) offers" }

# ---- link ----
$map = @{}
foreach ($line in [IO.File]::ReadAllLines($MapFile)) { $p = $line -split "`t"; if ($p.Count -ge 2 -and $p[0] -match '^\d+$') { $map[$p[0]] = $p[1] } }
$byGroup = @{}
foreach ($o in $prom) { if ($o.group) { if (-not $byGroup.ContainsKey($o.group)) { $byGroup[$o.group] = New-Object System.Collections.Generic.List[object] }; $byGroup[$o.group].Add($o) } }

function X([string]$s) { [Security.SecurityElement]::Escape([Net.WebUtility]::HtmlDecode($s)) }
$sb = New-Object Text.StringBuilder
$done = @{}; $n = 0; $inStock = 0; $cards = 0
function Add-Offer($o) {
  $sid = $map[$o.id]; $s = $sup[$sid]
  $gattr = if ($o.group) { " group_id=""$($o.group)""" } else { '' }
  [void]$sb.AppendLine("      <offer id=""$sid"" available=""$($s.available)""$gattr>")
  foreach ($t in 'name', 'name_ua', 'vendorCode') { $v = Get-Tag $o.body $t; if ($v) { [void]$sb.AppendLine("        <$t>$(X $v)</$t>") } }
  [void]$sb.AppendLine("        <price>$($s.price)</price>")
  [void]$sb.AppendLine('        <currencyId>UAH</currencyId>')
  if ($s.qty -ne $null) { [void]$sb.AppendLine("        <quantity_in_stock>$($s.qty)</quantity_in_stock>") }
  [void]$sb.AppendLine('      </offer>')
  $script:n++; if ($s.available -eq 'true') { $script:inStock++ }
}
foreach ($o in $prom) {
  if ($done.ContainsKey($o.id)) { continue }
  $members = if ($o.group) { $byGroup[$o.group] } else { @($o) }
  $linked = @($members | Where-Object { $map.ContainsKey($_.id) -and $sup.ContainsKey($map[$_.id]) })
  foreach ($x in $members) { $done[$x.id] = 1 }
  if ($linked.Count -eq 0) { continue }
  if ($o.group) { $cards++ }
  foreach ($x in $linked) { Add-Offer $x }
}
if ($n -lt $MinOffers) { throw "only $n offers linked (minimum $MinOffers): check update-map.tsv and the two feeds" }

$doc = New-Object Text.StringBuilder
[void]$doc.AppendLine('<?xml version="1.0" encoding="utf-8"?>')
[void]$doc.AppendLine("<yml_catalog date=""$((Get-Date).ToUniversalTime().AddHours(2).ToString('yyyy-MM-dd HH:mm'))"">")
[void]$doc.AppendLine('  <shop>')
[void]$doc.AppendLine('    <name>Rika-mebli</name>')
[void]$doc.AppendLine('    <company>Rika-mebli</company>')
[void]$doc.AppendLine('    <url>https://rika-mebli.com/</url>')
[void]$doc.AppendLine('    <currencies>')
[void]$doc.AppendLine('      <currency id="UAH" rate="1" />')
[void]$doc.AppendLine('    </currencies>')
[void]$doc.AppendLine('    <offers>')
[void]$doc.Append($sb.ToString())
[void]$doc.AppendLine('    </offers>')
[void]$doc.AppendLine('  </shop>')
[void]$doc.AppendLine('</yml_catalog>')
[IO.File]::WriteAllText($OutFile, $doc.ToString(), (New-Object Text.UTF8Encoding($false)))
[void][xml](Get-Content -Raw -Encoding UTF8 $OutFile)
"prom-update: $n offers ($inStock in stock), $cards cards; her Prom $($prom.Count), supplier $($sup.Count), map $($map.Count)"
