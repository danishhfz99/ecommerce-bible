# Profit per piece for Myntra (PRIVATE data: costs + ads). Called by update-myntra.ps1.
# Inputs (all in private\myntra, never pushed):
#   raw\order-flow-*.csv  Myntra Partner Portal > Payments > Payment Reports > Monthly > Order Flow
#   costs.csv             sku,cost,source  (Column U "Total cost", newest row per SKU in Riga Product Master)
#   skumap.csv            style,sku,myntra_sku
#   ads.csv               campaign,style,spend,units  (Myntra Ads > campaign > Styles tab, "This Month")
#   ads-meta.csv          key,value (period, spend, revenue, units, freeLeft, freeTotal from the Ads dashboard)
# Output: JSON string (returned on the pipeline).
param([string]$Priv)
$ErrorActionPreference = "Stop"
$flowFile = Get-ChildItem (Join-Path $Priv "raw") -Filter "order-flow-*.csv" | Sort-Object Name | Select-Object -Last 1
if (-not $flowFile) { return "null" }
$map = @{}; $style = @{}
Import-Csv (Join-Path $Priv "skumap.csv") | ForEach-Object { $map[$_.myntra_sku] = $_.sku; $style[$_.style] = $_.sku }
$cost = @{}; Import-Csv (Join-Path $Priv "costs.csv") | ForEach-Object { $cost[$_.sku] = [double]$_.cost }
$adsBy = @{}; $adUnits = @{}
foreach ($a in Import-Csv (Join-Path $Priv "ads.csv")) {
  $k = if ($style.ContainsKey($a.style)) { $style[$a.style] } else { "Style " + $a.style }
  $adsBy[$k] = [double]$adsBy[$k] + [double]$a.spend; $adUnits[$k] = [int]$adUnits[$k] + [int]$a.units
}
$meta = [ordered]@{}
Import-Csv (Join-Path $Priv "ads-meta.csv") | ForEach-Object { $meta[$_.key] = $(if ($_.value -match '^[0-9.]+$') { [double]$_.value } else { $_.value }) }

# only the columns we need; customer names never leave this script
$rows = Import-Csv $flowFile.FullName | ForEach-Object {
  [pscustomobject]@{
    sku = $(if ($map.ContainsKey($_.product_sku_code)) { $map[$_.product_sku_code] } else { $_.product_sku_code })
    date = $_.order_date.Substring(0, 10); sp = [double]$_.Total_Customer_Paid; pay = [double]$_.seller_paid_amount
    tcs = [double]$_.tcs_igst_amt + [double]$_.tcs_cgst_amt + [double]$_.tcs_sgst_amt
    ret = ($_.order_item_status -like "reverse*" -or $_.return_date)
  }
}
$skus = foreach ($g in ($rows | Group-Object sku)) {
  $n = $g.Count
  $sp = ($g.Group | ForEach-Object { $_.sp } | Measure-Object -Sum).Sum / $n
  $pay = ($g.Group | ForEach-Object { $_.pay } | Measure-Object -Sum).Sum / $n
  $tcs = ($g.Group | ForEach-Object { $_.tcs } | Measure-Object -Sum).Sum / $n
  $c = if ($cost.ContainsKey($g.Name)) { $cost[$g.Name] } else { $null }
  , @($g.Name, $n, @($g.Group | Where-Object { $_.ret }).Count, [math]::Round($sp, 2), [math]::Round($sp - $pay, 2), [math]::Round($sp * 3 / 103, 2), [math]::Round($tcs, 2), [math]::Round([double]$adsBy[$g.Name], 2), $c)
}
$ads = foreach ($k in $adsBy.Keys) { , @($k, [math]::Round($adsBy[$k], 2), $adUnits[$k]) }
$d = @($rows | ForEach-Object { $_.date } | Sort-Object)
$obj = [ordered]@{ from = $d[0]; to = $d[-1]; adMeta = $meta; skus = @($skus); ads = @($ads) }
ConvertTo-Json -InputObject $obj -Compress -Depth 5
