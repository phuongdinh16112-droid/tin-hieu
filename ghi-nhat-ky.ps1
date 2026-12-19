# Ghi nhat ky tin hieu thuc te: chay SAU lay-du-lieu.ps1 (du lieu cuoi ngay).
# Mo index.html?journal=1 bang trinh duyet chay ngam (Edge tren Windows, Chrome tren may chu GitHub),
# lay tin hieu Mua/Ban cua phien cuoi, noi vao journal.js.
# Moi phien chi ghi mot lan, khong ghi bu qua khu. h = SHA-256(prev|d|items) noi chuoi: sua dong cu la trang bao "GAY".
param(
  [string]$Root = $PSScriptRoot,
  [string]$Browser = '',
  # Tren may chu GitHub: dia chi trang qua may chu web tam (Chrome Linux khong mo duoc file://)
  [string]$Url = ''
)
$ErrorActionPreference = 'Stop'
if (-not $Browser) {
  $cands = @("C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe", "C:\Program Files\Microsoft\Edge\Application\msedge.exe",
             '/usr/bin/google-chrome', '/usr/bin/google-chrome-stable', '/usr/bin/chromium', '/usr/bin/chromium-browser')
  $Browser = $cands | Where-Object { Test-Path $_ } | Select-Object -First 1
  if (-not $Browser) { throw 'Khong tim thay Edge/Chrome de mo trang.' }
}
$jf = Join-Path $Root 'journal.js'
$lines = @()
if (Test-Path $jf) { $lines = @(Get-Content $jf -Encoding UTF8 | Where-Object { $_ -match '^\{"d":' } | ForEach-Object { $_.TrimEnd(',') }) }

$prof = Join-Path ([IO.Path]::GetTempPath()) ('jsnap-' + [guid]::NewGuid().ToString('N'))
$url = if ($Url) { $Url } else { ([uri](Join-Path $Root 'index.html')).AbsoluteUri + '?journal=1' }
Write-Host "Mo trang: $url"
$bargs = @('--headless=new', '--disable-gpu', '--no-first-run', "--user-data-dir=$prof", '--virtual-time-budget=60000', '--dump-dom', $url)
# Chrome tren may chu Linux cua GitHub can --no-sandbox
if ($Browser -notlike '*.exe') { $bargs = @('--no-sandbox') + $bargs }
try {
  $dom = & $Browser @bargs | Out-String
} finally { Remove-Item $prof -Recurse -Force -ErrorAction SilentlyContinue }
$m = [regex]::Match($dom, 'JSNAP(\{.*?\})\|(\[.*?\])JEND', 'Singleline')
if (-not $m.Success) {
  $i = $dom.IndexOf('jsnap')
  Write-Host ("DOM dai {0} ky tu; vi tri 'jsnap' = {1}" -f $dom.Length, $i)
  Write-Host ($(if ($i -ge 0) { $dom.Substring($i, [Math]::Min(400, $dom.Length - $i)) } else { $dom.Substring([Math]::Max(0, $dom.Length - 600)) }))
  throw 'Khong doc duoc tin hieu tu trang (trinh duyet khong tra ve #jsnap).' }
$head = $m.Groups[1].Value | ConvertFrom-Json
$items = [System.Net.WebUtility]::HtmlDecode($m.Groups[2].Value)
$d = [int64]$head.d

$lastD = 0; $prev = ''
if ($lines.Count) {
  $lm = [regex]::Match($lines[-1], '^\{"d":(\d+).*"h":"([0-9a-f]{64})"\}$')
  if (-not $lm.Success) { throw 'Dong cuoi journal.js sai dinh dang, khong ghi tiep.' }
  $lastD = [int64]$lm.Groups[1].Value; $prev = $lm.Groups[2].Value
}
if ($d -le $lastD) { Write-Host "Phien $d da co trong nhat ky (cuoi: $lastD). Khong ghi."; return }

$sha = [System.Security.Cryptography.SHA256]::Create()
$h = -join ($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes("$prev|$d|$items")) | ForEach-Object { $_.ToString('x2') })
$at = [DateTimeOffset]::UtcNow.ToOffset([TimeSpan]::FromHours(7)).ToString('yyyy-MM-dd HH:mm')
$lines += ('{"d":' + $d + ',"at":"' + $at + '","n":' + $head.n + ',"items":' + $items + ',"prev":"' + $prev + '","h":"' + $h + '"}')

$out = "// Nhat ky tin hieu thuc te, ghi tu dong boi ghi-nhat-ky.ps1. KHONG sua tay: trang kiem tra chuoi bam.`nwindow.JOURNAL=[`n" + ($lines -join ",`n") + "`n];`n"
[IO.File]::WriteAllText($jf, $out, (New-Object Text.UTF8Encoding $false))
$nb = ([regex]::Matches($items, '"s":"B"')).Count; $ns = ([regex]::Matches($items, '"s":"S"')).Count
Write-Host "Da ghi phien $d`: $nb Mua, $ns Ban. Tong $($lines.Count) phien."
