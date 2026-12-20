# Lay du lieu phai sinh cho trang "Tin hieu xu huong" tu API cong khai cua Vietcap.
# Ket qua: file phai-sinh.js nam canh index.html:
#   window.DERIV_DATA = { updated, src, daily:{VN30F1M,VN30}, hourly:{VN30F1M,VN30}, m1:{VN30F1M,VN30} }
# Moi nen: [moc, mo, cao, thap, dong, khoi luong]. Moc: ngay yyyyMMdd, gio yyyyMMddHH, phut yyyyMMddHHmm (gio VN).
# VN30F1M la hop dong tuong lai VN30 ky han gan nhat (Vietcap tu noi cac hop dong khi dao han).
# Gia tinh bang diem chi so; khoi luong phai sinh tinh bang so hop dong.
#
# Chay:   powershell -ExecutionPolicy Bypass -File .\lay-phai-sinh.ps1
# Tuy chon: -Days 5000 -Hours 5000 -Minutes 5000 (Vietcap tra toi da khoang 5000 nen moi lan)
param(
  [int]$Days = 5000,
  [int]$Hours = 5000,
  [int]$Minutes = 5000,
  [string]$Out = (Join-Path $PSScriptRoot 'phai-sinh.js')
)

$ErrorActionPreference = 'Stop'
[Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::InvariantCulture
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$Headers = @{ Referer = 'https://trading.vietcap.com.vn/'; Origin = 'https://trading.vietcap.com.vn'; 'User-Agent' = 'Mozilla/5.0' }
$ChartUrl = 'https://trading.vietcap.com.vn/api/chart/OHLCChart/gap-chart'
$VN = [TimeSpan]::FromHours(7)
$To = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()

function Get-Bars([string]$Sym, [string]$Tf, [int]$N) {
  $body = @{ timeFrame = $Tf; symbols = @($Sym); to = $To; countBack = $N } | ConvertTo-Json
  for ($i = 0; $i -lt 4; $i++) {
    try {
      $r = @(Invoke-RestMethod -Method Post -Uri $ChartUrl -Body $body -ContentType 'application/json' -Headers $Headers -TimeoutSec 60)[0]
      if ($r -and $r.t) { return $r }
    } catch { }
    Start-Sleep -Seconds (2 * ($i + 1))
  }
  return $null
}

function Format-Num($x) { if ($null -eq $x) { 'null' } else { [Math]::Round([double]$x, 2).ToString() } }

function Convert-Bars($b, [string]$Fmt) {
  if ($null -eq $b -or $null -eq $b.t) { return '[]' }
  $sb = New-Object Text.StringBuilder
  [void]$sb.Append('[')
  for ($i = 0; $i -lt $b.t.Count; $i++) {
    $ts = [DateTimeOffset]::FromUnixTimeSeconds([long]$b.t[$i])
    # nen ngay: lay ngay UTC (Vietcap dat moc 0:00 UTC); nen gio/phut: doi sang gio Viet Nam
    if ($Fmt -eq 'yyyyMMdd') { $key = $ts.UtcDateTime.ToString($Fmt) } else { $key = $ts.ToOffset($VN).ToString($Fmt) }
    if ($i) { [void]$sb.Append(',') }
    [void]$sb.Append("[$key,$(Format-Num $b.o[$i]),$(Format-Num $b.h[$i]),$(Format-Num $b.l[$i]),$(Format-Num $b.c[$i]),$([long]$b.v[$i])]")
  }
  [void]$sb.Append(']')
  return $sb.ToString()
}

$parts = @{ daily = @(); hourly = @(); m1 = @() }
$plan = @(
  @{ k = 'daily'; tf = 'ONE_DAY'; n = $Days; f = 'yyyyMMdd' },
  @{ k = 'hourly'; tf = 'ONE_HOUR'; n = $Hours; f = 'yyyyMMddHH' },
  @{ k = 'm1'; tf = 'ONE_MINUTE'; n = $Minutes; f = 'yyyyMMddHHmm' }
)
$fail = @()
foreach ($sym in 'VN30F1M', 'VN30') {
  foreach ($p in $plan) {
    $b = Get-Bars $sym $p.tf $p.n
    if ($null -eq $b) { $fail += "$sym/$($p.tf)"; continue }
    $parts[$p.k] += "`"$sym`":$(Convert-Bars $b $p.f)"
    Write-Host ("  {0} {1}: {2} nen" -f $sym, $p.tf, $b.t.Count)
  }
}
if (-not ($parts.daily -match '^"VN30F1M"')) { throw 'Khong lay duoc nen ngay VN30F1M' }

$stamp = [DateTimeOffset]::UtcNow.ToOffset($VN).ToString('yyyy-MM-dd HH:mm')
$js = "window.DERIV_DATA={`"updated`":`"$stamp`",`"src`":`"Vietcap`",`"daily`":{$($parts.daily -join ',')},`"hourly`":{$($parts.hourly -join ',')},`"m1`":{$($parts.m1 -join ',')}};"
[IO.File]::WriteAllText($Out, $js, (New-Object Text.UTF8Encoding $false))
Write-Host ("Xong: {0:N0} KB -> {1}" -f ((Get-Item $Out).Length / 1KB), $Out)
if ($fail.Count) { Write-Host ("Khong lay duoc: " + ($fail -join ', ')) }
