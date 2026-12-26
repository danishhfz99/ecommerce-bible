# Myntra update for "Myntra Snapshot - Riga" - PRIVATE Claude artifact (has cost + profit), built into private\myntra\site\
# Data: Myntra Partner Portal > Reports > MDirect_Orders_Report (CSV).
# Usage:  powershell -File scripts\update-myntra.ps1                 (uses every new *MDirect_Orders_Report*.csv in Downloads)
#         powershell -File scripts\update-myntra.ps1 -Csv <path> [-NoPush]
param([string[]]$Csv, [switch]$NoPush)
$ArtifactSlug = "352d2b27-6913-42b3-907e-44942ab38085"   # claude.ai/artifact/7ZrYsYtm8exhLNen7xJUct (private)
$ErrorActionPreference = "Stop"
$repo = Split-Path $PSScriptRoot -Parent
$priv = Join-Path $repo "private\myntra"
New-Item -ItemType Directory -Force (Join-Path $priv "raw") | Out-Null
$dot = [char]0xB7; $dash = [char]0x2013

if (-not $Csv) {
  $Csv = @(Get-ChildItem "$env:USERPROFILE\Downloads" -Filter "*MDirect_Orders_Report*.csv" | Sort-Object LastWriteTime | ForEach-Object { $_.FullName })
  if (-not $Csv) { throw "No MDirect_Orders_Report CSV found in Downloads." }
}

# Myntra status code + dates -> our status (same rules as myntraStat() in the page)
function Get-Stat($code, $del, $rto, $ret, $lost, $canc) {
  if ($ret) { return "RETURNED" }; if ($rto) { return "RTO" }; if ($lost) { return "LOST" }
  $c = ("" + $code).Trim().ToUpper()
  if ($c -in @("F", "IC", "CANCELLED") -or $canc) { return "CANCELLED" }
  if ($del -or $c -in @("C", "DL", "D")) { return "DELIVERED" }
  if ($c -in @("SH", "IT")) { return "SHIPPED" }
  if ($c -in @("PK", "RFR", "ST")) { return "PACKED" }
  if ($c.StartsWith("RT")) { return "RTO" }
  if ($c -eq "L") { return "LOST" }
  return "PENDING"
}

$masterPath = Join-Path $priv "master.csv"
$master = @{}
if (Test-Path $masterPath) { Import-Csv $masterPath | ForEach-Object { $master[$_.id] = $_ } }
$before = $master.Count; $new = 0; $changed = @{}; $codes = @{}

foreach ($path in $Csv) {
  Write-Output "FILE: $(Split-Path $path -Leaf)"
  $dest = Join-Path $priv "raw"; if ((Split-Path (Resolve-Path $path) -Parent) -ne (Resolve-Path $dest).Path) { Copy-Item $path $dest -Force }   # private archive, never pushed
  $rows = @(Import-Csv $path)
  if ($rows.Count -eq 0) { Write-Output "  (empty)"; continue }
  $cols = $rows[0].PSObject.Properties.Name
  foreach ($c in @("order line id", "created on", "order status", "seller sku code", "state", "final amount", "total mrp", "seller price")) {
    if ($cols -notcontains $c) { throw "This does not look like a Myntra MDirect orders report (missing '$c')." }
  }
  foreach ($r in $rows) {
    $id = ("" + $r.'order line id').Trim(); if (-not $id) { continue }
    $code = ("" + $r.'order status').Trim(); $codes[$code] = 1 + [int]$codes[$code]
    $o = [pscustomobject]@{
      id = $id; date = ("" + $r.'created on').Substring(0, 10)
      status = Get-Stat $code $r.'delivered on' $r.'rto creation date' $r.'return creation date' $r.'lost date' $r.'cancelled on'
      code = $code; state = ("" + $r.state).Trim(); sku = ("" + $r.'seller sku code').Trim()
      paid = $r.'final amount'; mrp = $r.'total mrp'; payout = $r.'seller price'
    }
    if ($master.ContainsKey($id)) { $old = $master[$id].status; if ($old -ne $o.status) { $k = "$old -> $($o.status)"; $changed[$k] = 1 + [int]$changed[$k] } } else { $new++ }
    $master[$id] = $o   # files are read oldest first, so the newest status wins
  }
}
if ($master.Count -eq 0) { Write-Output "NO_ORDERS"; exit 0 }
$all = @($master.Values | Sort-Object date, id)
$all | Export-Csv $masterPath -NoTypeInformation -Encoding UTF8

# public data: [date, status, state, sku, paid, mrp, payout] - no order IDs
$arr = foreach ($m in $all) { , @($m.date, $m.status, $m.state, $m.sku, ($m.paid -as [double]), ($m.mrp -as [double]), ($m.payout -as [double])) }
$json = ConvertTo-Json -InputObject @($arr) -Compress -Depth 3
$fmt = { param($d) ([datetime]::ParseExact($d, "yyyy-MM-dd", $null)).ToString("d MMM yyyy") }
$from = & $fmt $all[0].date; $to = & $fmt $all[-1].date
$label = "Data: Myntra orders $dot $from $dash $to $dot updated $((Get-Date).ToString('d MMM yyyy, h:mm tt'))"
$tabs = '<nav class="tabs" aria-label="Marketplace"><a href="https://danishhfz99.github.io/ecommerce-bible/" target="_blank" rel="noopener">Meesho</a><a class="on" href="#" aria-current="page">Myntra</a></nav>'
$ue = (& (Join-Path $PSScriptRoot "myntra-ue.ps1") -Priv $priv | Out-String).Trim()
if (-not $ue) { $ue = "null" }
$tpl = [IO.File]::ReadAllText((Join-Path $repo "src\myntra-template.html"))
$html = $tpl.Replace("__ROWS__", $json).Replace("__LABEL__", $label).Replace("__TABS__", $tabs).Replace("__EYEBROW__", "RIGA $dot Myntra $dot Sales Intelligence").Replace("__DOCTITLE__", "Myntra Snapshot - Riga").Replace("__UE__", $ue).Replace("../assets/", "assets/")
$site = Join-Path $priv "site"
New-Item -ItemType Directory -Force (Join-Path $site "assets") | Out-Null
Copy-Item (Join-Path $repo "assets\riga-logo.png"), (Join-Path $repo "assets\riga-icon.png") (Join-Path $site "assets") -Force
[IO.File]::WriteAllText((Join-Path $site "index.html"), $html, (New-Object Text.UTF8Encoding $false))
Write-Output "BUILT: $site\index.html (publish to artifact $ArtifactSlug with publish_files: index.html + assets/riga-logo.png + assets/riga-icon.png)"

$live = @($all | Where-Object { $_.status -notin @("CANCELLED", "RTO", "RETURNED", "LOST") })
Write-Output "TOTAL_ORDERS: $($all.Count) (was $before)"
Write-Output "NEW_ORDERS: $new"
Write-Output "STATUS_CHANGES: $(($changed.GetEnumerator() | ForEach-Object { "$($_.Key) x$($_.Value)" }) -join '; ')"
Write-Output "RANGE: $from to $to"
Write-Output "MYNTRA_CODES_SEEN: $(($codes.GetEnumerator() | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ', ')"
Write-Output "MONEY: paid $([math]::Round(($all | ForEach-Object { [double]$_.paid } | Measure-Object -Sum).Sum)) | mrp $([math]::Round(($all | ForEach-Object { [double]$_.mrp } | Measure-Object -Sum).Sum)) | payout(kept) $([math]::Round(($live | ForEach-Object { [double]$_.payout } | Measure-Object -Sum).Sum))"
Write-Output "BY_STATUS:"; $all | Group-Object status | Sort-Object Count -Descending | ForEach-Object { "  $($_.Name): $($_.Count)" }
Write-Output "TOP_SKUS:"; $all | Group-Object sku | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object { "  $($_.Name): $($_.Count)" }
Write-Output "TOP_STATES:"; $all | Group-Object state | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object { "  $($_.Name): $($_.Count)" }

if (-not $NoPush) {
  $ErrorActionPreference = "Continue"
  Push-Location $repo
  git add src/myntra-template.html scripts/update-myntra.ps1 scripts/myntra-ue.ps1   # code only; the page itself stays private
  git commit -q -m "Myntra update $((Get-Date).ToString('yyyy-MM-dd')): $($all.Count) orders ($new new)" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
  cmd /c "git push -q 2>&1"
  if ($LASTEXITCODE -ne 0) { Write-Output "PUSH_FAILED"; Pop-Location; exit 1 }
  Pop-Location
  Write-Output "PUSHED: code only (page is private)"
}
