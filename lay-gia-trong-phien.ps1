# Lay gia trong phien (nen ngay dang hinh thanh + vai nen gio gan nhat) cho cac ma da co trong data.js.
# Ket qua: live.js nho (vai tram KB). Trang gop cac nen nay vao du lieu cua data.js khi mo.
# Chay nhanh (~30 giay), dung de cap nhat nhieu lan trong phien; cuoi ngay van chay lay-du-lieu.ps1.
#
# Chay:   powershell -ExecutionPolicy Bypass -File .\lay-gia-trong-phien.ps1
param(
  [int]$Threads = 12,
  [string]$Data = (Join-Path $PSScriptRoot 'data.js'),
  [string]$Out = (Join-Path $PSScriptRoot 'live.js')
)

$ErrorActionPreference = 'Stop'
[Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::InvariantCulture
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
[Net.ServicePointManager]::DefaultConnectionLimit = 64

# Danh sach ma = cac khoa trong muc "daily" cua data.js (moi ma bat dau bang "XXX":[[ )
$raw = [IO.File]::ReadAllText($Data)
$end = $raw.IndexOf('"hourly":{')
$tick = @([regex]::Matches($raw.Substring(0, $end), '"([A-Z0-9]{3,7})":\[\[') | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique)
if ($tick.Count -eq 0) { throw 'Khong doc duoc danh sach ma tu data.js' }

$to = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
$work = @'
param($t, $to)
[Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::InvariantCulture
$H = @{ Referer = 'https://trading.vietcap.com.vn/'; Origin = 'https://trading.vietcap.com.vn'; 'User-Agent' = 'Mozilla/5.0' }
$VN = [TimeSpan]::FromHours(7)
$scale = if ($t -eq 'VNINDEX') { 1 } else { 1000 }
function Get-B($tf, $n) {
  $body = @{ timeFrame = $tf; symbols = @($t); to = $to; countBack = $n } | ConvertTo-Json
  for ($i = 0; $i -lt 3; $i++) {
    try { return @(Invoke-RestMethod -Method Post -Uri 'https://trading.vietcap.com.vn/api/chart/OHLCChart/gap-chart' -Body $body -ContentType 'application/json' -Headers $H -TimeoutSec 20)[0] } catch { Start-Sleep -Seconds (1 + $i) }
  }
  return $null
}
function Conv($b, $hourly) {
  if ($null -eq $b -or $null -eq $b.t) { return $null }
  $o = for ($i = 0; $i -lt $b.t.Count; $i++) {
    $ts = [DateTimeOffset]::FromUnixTimeSeconds([long]$b.t[$i])
    $k = if ($hourly) { $ts.ToOffset($VN).ToString('yyyyMMddHH') } else { $ts.UtcDateTime.ToString('yyyyMMdd') }
    $f = { param($x) [Math]::Round([double]$x / $scale, 4).ToString() }
    "[$k,$(& $f $b.o[$i]),$(& $f $b.h[$i]),$(& $f $b.l[$i]),$(& $f $b.c[$i]),$([long]$b.v[$i])]"
  }
  return '[' + ($o -join ',') + ']'
}
[pscustomobject]@{ t = $t; d = (Conv (Get-B 'ONE_DAY' 3) $false); h = (Conv (Get-B 'ONE_HOUR' 12) $true) }
'@

$pool = [RunspaceFactory]::CreateRunspacePool(1, $Threads); $pool.Open()
$jobs = foreach ($t in $tick) {
  $ps = [PowerShell]::Create(); $ps.RunspacePool = $pool
  [void]$ps.AddScript($work).AddArgument($t).AddArgument($to)
  [pscustomobject]@{ P = $ps; H = $ps.BeginInvoke() }
}
$daily = @(); $hourly = @(); $fail = @()
foreach ($j in $jobs) {
  $r = $null; try { $r = @($j.P.EndInvoke($j.H))[0] } catch { }
  $j.P.Dispose()
  if ($null -eq $r -or -not $r.d) { if ($r) { $fail += $r.t }; continue }
  $daily += "`"$($r.t)`":$($r.d)"
  if ($r.h) { $hourly += "`"$($r.t)`":$($r.h)" }
}
$pool.Close()

# gio Viet Nam ca khi chay tren may chu GitHub (UTC)
$stamp = [DateTimeOffset]::UtcNow.ToOffset([TimeSpan]::FromHours(7)).ToString('yyyy-MM-dd HH:mm')
$js = "window.LIVE_DATA={`"updated`":`"$stamp`",`"daily`":{$($daily -join ',')},`"hourly`":{$($hourly -join ',')}};"
[IO.File]::WriteAllText($Out, $js, (New-Object Text.UTF8Encoding $false))
Write-Host ("Xong gia trong phien: {0}/{1} ma, {2:N0} KB -> {3}" -f $daily.Count, $tick.Count, ((Get-Item $Out).Length / 1KB), $Out)
if ($fail.Count) { Write-Host ("Khong lay duoc: " + ($fail -join ', ')) }
