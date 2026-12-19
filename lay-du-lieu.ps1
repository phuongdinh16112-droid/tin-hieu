# Lay du lieu that cho trang "Tin hieu xu huong" tu API cong khai cua Vietcap (gia) va SSI (gia goc).
# Ket qua: file data.js nam canh index.html. Mo index.html (hoac cap nhat artifact) la trang tu nap.
#
# Mac dinh: quet toan bo co phieu HOSE, HNX, UPCoM va giu cac ma co gia tri giao dich
# trung binh 60 phien tren -MinValue ty dong/phien.
#
# Chay:   powershell -ExecutionPolicy Bypass -File .\lay-du-lieu.ps1
# Tuy chon: -MinValue 5   -Tickers FPT,HPG,VCB (bo qua buoc loc)   -Days 1000   -Hours 400
#           -Threads 8   -NoFA   -NoAdj (bo qua gia goc SSI, chay nhanh hon)
param(
  [string[]]$Tickers = @(),
  [double]$MinValue = 5,
  [int]$Days = 1000,
  [int]$Hours = 400,
  [int]$Threads = 8,
  [switch]$NoFA,
  [switch]$NoAdj,
  # Cho nghien cuu: giu moi ma TUNG co gia tri TB 60 phien > MinValue o bat ky thoi diem nao trong -Days phien
  # (tranh loi chi backtest tren ma dang thanh khoan hom nay). Chi lay nen ngay.
  [switch]$EverLiquid,
  [string]$Out = (Join-Path $PSScriptRoot 'data.js')
)

$ErrorActionPreference = 'Stop'
# powershell -File truyen "FPT,HPG" thanh mot chuoi, nen tach lai theo dau phay
$Tickers = @($Tickers | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim().ToUpper() } | Where-Object { $_ })
[Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::InvariantCulture
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
[Net.ServicePointManager]::DefaultConnectionLimit = 64

$Ctx = @{ To = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds(); Days = $Days; Hours = $Hours; NoFA = [bool]$NoFA; NoAdj = [bool]$NoAdj }

# Cac ham dung chung, nap vao tung luong chay song song.
$Lib = @'
$ErrorActionPreference = 'Stop'
[Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::InvariantCulture
$Headers = @{ Referer = 'https://trading.vietcap.com.vn/'; Origin = 'https://trading.vietcap.com.vn'; 'User-Agent' = 'Mozilla/5.0' }
$SsiHeaders = @{ 'User-Agent' = 'Mozilla/5.0'; Origin = 'https://iboard.ssi.com.vn'; Referer = 'https://iboard.ssi.com.vn/' }
$ChartUrl = 'https://trading.vietcap.com.vn/api/chart/OHLCChart/gap-chart'
$VN = [TimeSpan]::FromHours(7)

function Invoke-Retry([scriptblock]$Call) {
  for ($i = 0; $i -lt 4; $i++) {
    try { return & $Call } catch { Start-Sleep -Seconds (2 * ($i + 1)) }
  }
  return $null
}

function Get-Bars([string]$Sym, [string]$Tf, [int]$N) {
  # API tra ve rong khi hoi nhieu ma mot luc, nen moi lan chi hoi mot ma
  $body = @{ timeFrame = $Tf; symbols = @($Sym); to = $ctx.To; countBack = $N } | ConvertTo-Json
  $r = Invoke-Retry { Invoke-RestMethod -Method Post -Uri $ChartUrl -Body $body -ContentType 'application/json' -Headers $Headers -TimeoutSec 30 }
  if ($null -eq $r) { return $null }
  return @($r)[0]
}

function Format-Num($x) { if ($null -eq $x) { 'null' } else { [Math]::Round([double]$x, 4).ToString() } }

# Gia co phieu tra ve theo dong; trang dung don vi nghin dong. Chi so giu nguyen diem.
function Convert-Bars($b, [bool]$Hourly, [double]$Scale) {
  if ($null -eq $b -or $null -eq $b.t) { return '[]' }
  $sb = New-Object Text.StringBuilder
  [void]$sb.Append('[')
  for ($i = 0; $i -lt $b.t.Count; $i++) {
    $ts = [DateTimeOffset]::FromUnixTimeSeconds([long]$b.t[$i])
    if ($Hourly) { $key = $ts.ToOffset($VN).ToString('yyyyMMddHH') } else { $key = $ts.UtcDateTime.ToString('yyyyMMdd') }
    if ($i) { [void]$sb.Append(',') }
    [void]$sb.Append("[$key,$(Format-Num ($b.o[$i]/$Scale)),$(Format-Num ($b.h[$i]/$Scale)),$(Format-Num ($b.l[$i]/$Scale)),$(Format-Num ($b.c[$i]/$Scale)),$([long]$b.v[$i])]")
  }
  [void]$sb.Append(']')
  return $sb.ToString()
}

function Get-FA([string]$Sym) {
  $r = Invoke-Retry { Invoke-RestMethod -Uri "https://iq.vietcap.com.vn/api/iq-insight-service/v1/company/$Sym/statistics-financial" -Headers $Headers -TimeoutSec 30 }
  if ($null -eq $r -or $null -eq $r.data) { return $null }
  $d = @($r.data | Where-Object { $_.marketCap } | Sort-Object { [int]$_.year * 10 + [int]$_.quarter })
  if ($d.Count -eq 0) { return $null }
  $l = $d[-1]
  $p = $d | Where-Object { [int]$_.year -eq [int]$l.year - 1 -and [int]$_.quarter -eq [int]$l.quarter } | Select-Object -First 1
  # Loi nhuan TTM = von hoa / PE ; doanh thu TTM = von hoa / PS. Tang truong = so cung ky nam truoc.
  $g = {
    param($a, $b, $f)
    if ($null -eq $b -or -not ($a.$f -gt 0) -or -not ($b.$f -gt 0)) { return $null }
    $x = $a.marketCap / $a.$f; $y = $b.marketCap / $b.$f
    if ($y -le 0) { return $null }
    return ($x / $y - 1) * 100
  }
  $pe = if ($l.pe -gt 0) { $l.pe } else { $null }
  $pb = if ($l.pb -gt 0) { $l.pb } else { $null }
  return "{`"q`":`"$($l.year)Q$($l.quarter)`",`"pe`":$(Format-Num $pe),`"pb`":$(Format-Num $pb),`"roe`":$(Format-Num ($l.roe*100)),`"roa`":$(Format-Num ($l.roa*100)),`"de`":$(Format-Num $l.debtPerEquity),`"pg`":$(Format-Num (& $g $l $p 'pe')),`"rg`":$(Format-Num (& $g $l $p 'ps'))}"
}

# Gia Vietcap la gia da dieu chinh co tuc/chia tach. SSI tra ca gia goc (closeRaw) lan gia dieu chinh,
# nen lay he so goc/dieu chinh theo tung phien de trang hien thi dung gia da khop thuc te.
# Chi luu cac diem he so thay doi: [[yyyymmdd, heso], ...] tang dan theo ngay.
function Get-Adj([string]$Sym, [string]$From) {
  $rows = @(); $page = 1
  $toD = [DateTimeOffset]::UtcNow.ToOffset([TimeSpan]::FromHours(7)).ToString('dd/MM/yyyy')
  while ($true) {
    $u = "https://iboard-api.ssi.com.vn/statistics/company/ssmi/stock-info?symbol=$Sym&page=$page&pageSize=40&fromDate=$From&toDate=$toD"
    $r = Invoke-Retry { Invoke-RestMethod -Uri $u -Headers $SsiHeaders -TimeoutSec 30 }
    if ($null -eq $r -or $null -eq $r.data -or $r.data.Count -eq 0) { break }
    $rows += $r.data
    if ($rows.Count -ge [int]$r.paging.total) { break }
    $page++
  }
  if ($rows.Count -eq 0) { return $null }
  $pts = $rows | Where-Object { [double]$_.close -gt 0 -and [double]$_.closeRaw -gt 0 } | ForEach-Object {
    $p = $_.tradingDate.Split('/')
    [pscustomobject]@{ k = [int]($p[2] + $p[1] + $p[0]); f = [Math]::Round([double]$_.closeRaw / [double]$_.close, 5) }
  } | Sort-Object k
  $out = @(); $last = $null
  foreach ($x in $pts) { if ($null -eq $last -or [Math]::Abs($x.f - $last) -gt 0.0005) { $out += "[$($x.k),$($x.f)]"; $last = $x.f } }
  return '[' + ($out -join ',') + ']'
}
'@

# Chay $Body cho tung phan tu cua $Items tren $Threads luong. $Body nhan $it va $ctx.
function Invoke-Parallel($Items, [string]$Body, [string]$Label) {
  $pool = [RunspaceFactory]::CreateRunspacePool(1, $Threads); $pool.Open()
  $script = "param(`$it, `$ctx)`n$Lib`n$Body"
  $jobs = foreach ($it in $Items) {
    $ps = [PowerShell]::Create(); $ps.RunspacePool = $pool
    [void]$ps.AddScript($script).AddArgument($it).AddArgument($Ctx)
    [pscustomobject]@{ P = $ps; H = $ps.BeginInvoke() }
  }
  $res = New-Object Collections.Generic.List[object]; $n = 0
  foreach ($j in $jobs) {
    try { foreach ($o in $j.P.EndInvoke($j.H)) { $res.Add($o) } } catch { }
    $j.P.Dispose(); $n++
    if ($n % 50 -eq 0 -or $n -eq $jobs.Count) { Write-Host ("  {0}: {1}/{2}" -f $Label, $n, $jobs.Count) }
  }
  $pool.Close()
  return $res
}

# Ma nganh tu ICB cap 2 cua Vietcap (trang doi ma sang ten nganh; ma da phan loai tay duoc uu tien).
function Get-SecCode($s) {
  $en = [string]$s.enOrganName
  switch ([string]$s.icbCode2) {
    '8300' { 'bank' } '8700' { 'broker' } '8500' { 'ins' }
    '8600' { if ($en -match 'Industrial (Park|Zone)|IDICO|Kinh Bac') { 'kcn' } else { 're' } }
    '1700' { if ($en -match 'Steel|Metal') { 'steel' } else { 'res' } }
    '2300' { 'cons' }
    '2700' { if ($en -match 'Transport|Port|Logistic|Shipping|Maritime|Marine|Airline|Airport|Aviation|Railway|Container|Tanker') { 'trans' } else { 'ind' } }
    '0500' { 'oil' } '1300' { 'chem' } '3500' { 'food' }
    { $_ -in '3300', '3700' } { 'goods' }
    '4500' { 'health' } '5300' { 'retail' }
    { $_ -in '5500', '5700' } { 'travel' }
    { $_ -in '6500', '9500' } { 'tech' }
    '7500' { 'util' }
    default { 'other' }
  }
}

$Headers = @{ Referer = 'https://trading.vietcap.com.vn/'; Origin = 'https://trading.vietcap.com.vn'; 'User-Agent' = 'Mozilla/5.0' }
$all = Invoke-RestMethod -Uri 'https://trading.vietcap.com.vn/api/price/symbols/getAll' -Headers $Headers -TimeoutSec 60
$stocks = @($all | Where-Object { $_.type -eq 'STOCK' -and $_.board -in 'HSX', 'HNX', 'UPCOM' -and $_.symbol.Length -eq 3 })
$secOf = @{}; foreach ($s in $stocks) { $secOf[$s.symbol] = Get-SecCode $s }

if ($Tickers.Count -eq 0 -and $EverLiquid) {
  $Ctx.Min = $MinValue * 1e9
  Write-Host ("Loc {0} co phieu: tung co gia tri TB 60 phien > {1} ty..." -f $stocks.Count, $MinValue)
  $liq = Invoke-Parallel ($stocks | ForEach-Object { $_.symbol }) @'
$b = Get-Bars $it 'ONE_DAY' $ctx.Days
if ($null -eq $b -or $null -eq $b.c -or $b.c.Count -lt 60) { return }
$s = 0; $mx = 0
for ($i = 0; $i -lt $b.c.Count; $i++) { $s += [double]$b.c[$i] * [double]$b.v[$i]; if ($i -ge 60) { $s -= [double]$b.c[$i-60] * [double]$b.v[$i-60] }; if ($i -ge 59 -and $s / 60 -gt $mx) { $mx = $s / 60 } }
if ($mx -gt $ctx.Min) { [pscustomobject]@{ t = $it; val = $mx / 1e9 } }
'@ 'loc'
  $Tickers = @($liq | Sort-Object val -Descending | ForEach-Object { $_.t })
  Write-Host ("Giu {0} ma." -f $Tickers.Count)
}
elseif ($Tickers.Count -eq 0) {
  Write-Host ("Loc thanh khoan {0} co phieu (gia tri TB 60 phien > {1} ty)..." -f $stocks.Count, $MinValue)
  $liq = Invoke-Parallel ($stocks | ForEach-Object { $_.symbol }) @'
$b = Get-Bars $it 'ONE_DAY' 60
if ($null -eq $b -or $null -eq $b.c -or $b.c.Count -lt 20) { return }
$v = 0; for ($i = 0; $i -lt $b.c.Count; $i++) { $v += [double]$b.c[$i] * [double]$b.v[$i] }
[pscustomobject]@{ t = $it; val = $v / $b.c.Count / 1e9 }
'@ 'loc'
  $Tickers = @($liq | Where-Object { $_.val -gt $MinValue } | Sort-Object val -Descending | ForEach-Object { $_.t })
  Write-Host ("Giu {0} ma." -f $Tickers.Count)
}

Write-Host ("Tai du lieu {0} ma + VNINDEX..." -f $Tickers.Count)
$res = Invoke-Parallel (@('VNINDEX') + $Tickers) @'
$o = [pscustomobject]@{ t = $it; daily = $null; hourly = $null; adj = $null; fa = $null }
$scale = if ($it -eq 'VNINDEX') { 1 } else { 1000 }
$d = Get-Bars $it 'ONE_DAY' $ctx.Days
if ($null -eq $d -or $null -eq $d.t -or $d.t.Count -lt 60) { return $o }
$o.daily = Convert-Bars $d $false $scale
if ($ctx.Hours -gt 0) {
  $h = Get-Bars $it 'ONE_HOUR' $ctx.Hours
  if ($h -and $h.t) { $o.hourly = Convert-Bars $h $true $scale }
}
if (-not $ctx.NoAdj -and $it -ne 'VNINDEX') {
  $from = [DateTimeOffset]::FromUnixTimeSeconds([long]$d.t[0]).UtcDateTime.ToString('dd/MM/yyyy')
  try { $o.adj = Get-Adj $it $from } catch { }
}
if (-not $ctx.NoFA -and $it -ne 'VNINDEX') { try { $o.fa = Get-FA $it } catch { } }
$o
'@ 'tai'

$daily = @(); $hourly = @(); $fa = @(); $adj = @(); $sec = @(); $fail = @()
foreach ($o in $res) {
  if (-not $o.daily) { $fail += $o.t; continue }
  $daily += "`"$($o.t)`":$($o.daily)"
  if ($o.hourly) { $hourly += "`"$($o.t)`":$($o.hourly)" }
  if ($o.adj) { $adj += "`"$($o.t)`":$($o.adj)" }
  if ($o.fa) { $fa += "`"$($o.t)`":$($o.fa)" }
  if ($secOf[$o.t]) { $sec += "`"$($o.t)`":`"$($secOf[$o.t])`"" }
}

# gio Viet Nam ca khi chay tren may chu GitHub (UTC)
$stamp = [DateTimeOffset]::UtcNow.ToOffset([TimeSpan]::FromHours(7)).ToString('yyyy-MM-dd HH:mm')
$js = "window.REAL_DATA={`"updated`":`"$stamp`",`"src`":`"Vietcap`",`"min`":$MinValue,`"daily`":{$($daily -join ',')},`"hourly`":{$($hourly -join ',')},`"fa`":{$($fa -join ',')},`"adj`":{$($adj -join ',')},`"sec`":{$($sec -join ',')}};"
[IO.File]::WriteAllText($Out, $js, (New-Object Text.UTF8Encoding $false))
Write-Host ("Xong: {0} ma, {1:N0} KB -> {2}" -f ($daily.Count), ((Get-Item $Out).Length / 1KB), $Out)
if ($fail.Count) { Write-Host ("Khong lay duoc: " + ($fail -join ', ')) }
