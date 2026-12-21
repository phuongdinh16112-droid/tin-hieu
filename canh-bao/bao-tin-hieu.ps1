# Báo tín hiệu trong phiên cho bot basis VN30F1M (giống luật của bot trên trang "Tín hiệu xu hướng").
# Mỗi phút lấy nến 15 phút VN30F1M và VN30 từ Vietcap; khi một nến 15 phút đóng thì mô phỏng lại cả phiên hôm nay
# theo đúng luật bot và bật thông báo Windows cho mỗi việc mới: vào lệnh, nhồi lệnh, dời cắt lỗ, thoát lệnh, nghỉ do lỗ ngày.
# Công cụ CHỈ BÁO, không đặt lệnh.
#
# Chạy trong phiên:     powershell -ExecutionPolicy Bypass -File .\bao-tin-hieu.ps1
# Chạy lại một phiên cũ: powershell -ExecutionPolicy Bypass -File .\bao-tin-hieu.ps1 -Replay 20261218
# Thử thông báo:        powershell -ExecutionPolicy Bypass -File .\bao-tin-hieu.ps1 -TestToast
# Gửi về điện thoại qua ntfy: đặt biến môi trường NTFY_TOPIC (hoặc -Topic). Trên GitHub dùng secret NTFY_TOPIC.
# -Until 1135: dừng sau phiên sáng (GitHub chạy 2 lượt: sáng và chiều). -NoToast: không bật thông báo Windows.
param([string]$Replay = '', [switch]$TestToast, [switch]$Once, [int]$Until = 1458, [switch]$NoToast, [string]$Topic = $env:NTFY_TOPIC, [string]$Ledger = '')

$ErrorActionPreference = 'Stop'
[Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::InvariantCulture
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$Here = $PSScriptRoot
$Cfg = Get-Content (Join-Path $Here 'cau-hinh.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$LogDir = Join-Path $Here 'nhat-ky'; if (-not (Test-Path $LogDir)) { New-Item -ItemType Directory $LogDir | Out-Null }
$VN = [TimeSpan]::FromHours(7)
function Now-VN { [DateTimeOffset]::UtcNow.ToOffset($VN) }

# ---------- tham số ----------
$P = @{
  cap = [double]$Cfg.von_trieu * 1e6; risk = [double]$Cfg.rui_ro_moi_lenh_pct / 100; dayLoss = [double]$Cfg.lo_toi_da_ngay_pct / 100
  kS = [double]$Cfg.cat_lo_atr; kT = [double]$Cfg.trailing_atr; tr2At = [double]$Cfg.siet_trailing_khi_lai_R; tr2K = [double]$Cfg.siet_trailing_atr; pyr = [int]$Cfg.nhoi_toi_da; pyrStep = [double]$Cfg.nhoi_khi_di_dung_atr
  pyrFrac = [double]$Cfg.nhoi_bang_ty_le_lenh_dau; maxT = [int]$Cfg.so_lenh_toi_da_ngay; mar = [double]$Cfg.ky_quy_pct / 100
  marUse = [double]$Cfg.dung_toi_da_von_lam_ky_quy_pct / 100; cost = [double]$Cfg.phi_truot_gia_diem; t = [double]$Cfg.nguong_z_basis
  N = [int]$Cfg.so_nen_tinh_basis; cut = [int]$Cfg.khong_mo_lenh_tu; M = 1e5; lossPause = [int]$Cfg.nghi_sau_so_lenh_thua_lien_tiep; regCut = [double]$Cfg.khoi_luong_khi_xu_huong_bien_dong
  dir = $(switch ($Cfg.huong) { 'chi_long' { 1 } 'chi_short' { -1 } default { 0 } })
}

# ---------- thông báo ----------
$AppId = '{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\WindowsPowerShell\v1.0\powershell.exe'
$CanToast = -not $NoToast -and ($PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows)
function Send-Ntfy([string]$Title, [string]$Text, [int]$Prio) {
  if (-not $Topic) { return }
  $j = @{ topic = $Topic; title = $Title; message = $Text; priority = $Prio } | ConvertTo-Json -Compress
  for ($i = 0; $i -lt 3; $i++) { try { $null = Invoke-RestMethod -Method Post -Uri 'https://ntfy.sh/' -Body ([Text.Encoding]::UTF8.GetBytes($j)) -ContentType 'application/json; charset=utf-8' -TimeoutSec 20; return } catch { Start-Sleep 3 } }
  Write-Host "Không gửi được ntfy: $Title"
}
function Show-Toast([string]$Title, [string]$Text, [int]$Prio = 4) {
  Send-Ntfy $Title $Text $Prio
  if (-not $CanToast) { return }
  try {
    $null = [Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime]
    $null = [Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom.XmlDocument, ContentType = WindowsRuntime]
    $esc = { param($s) [Security.SecurityElement]::Escape($s) }
    $xml = "<toast scenario='reminder'><visual><binding template='ToastGeneric'><text>$(& $esc $Title)</text><text>$(& $esc $Text)</text></binding></visual>$(if ($Cfg.am_thanh) { "<audio src='ms-winsoundevent:Notification.Default'/>" } else { "<audio silent='true'/>" })<actions><action content='Đã xem' arguments='ok' activationType='background'/></actions></toast>"
    $doc = New-Object Windows.Data.Xml.Dom.XmlDocument; $doc.LoadXml($xml)
    [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($AppId).Show((New-Object Windows.UI.Notifications.ToastNotification $doc))
  } catch {
    try { Add-Type -AssemblyName System.Windows.Forms; $n = New-Object System.Windows.Forms.NotifyIcon; $n.Icon = [Drawing.SystemIcons]::Information; $n.Visible = $true; $n.ShowBalloonTip(15000, $Title, $Text, 'Info'); Start-Sleep 1 } catch { }
  }
}
function Write-Log([string]$Day, [string]$Line) {
  $s = "$((Now-VN).ToString('HH:mm:ss'))  $Line"; Write-Host $s
  Add-Content -Path (Join-Path $LogDir "$Day.txt") -Value $s -Encoding UTF8
}



# ---------- dữ liệu Vietcap ----------
$Headers = @{ Referer = 'https://trading.vietcap.com.vn/'; Origin = 'https://trading.vietcap.com.vn'; 'User-Agent' = 'Mozilla/5.0' }
function Get-Bars([string]$Sym, [string]$Tf, [int]$N, [long]$To) {
  $body = @{ timeFrame = $Tf; symbols = @($Sym); to = $To; countBack = $N } | ConvertTo-Json
  for ($i = 0; $i -lt 3; $i++) {
    try { $r = @(Invoke-RestMethod -Method Post -Uri 'https://trading.vietcap.com.vn/api/chart/OHLCChart/gap-chart' -Body $body -ContentType 'application/json' -Headers $Headers -TimeoutSec 30)[0]; if ($r -and $r.t) { return $r } } catch { }
    Start-Sleep -Seconds (2 * ($i + 1))
  }
  return $null
}
function Convert-15([object]$b) {
  $out = New-Object System.Collections.Generic.List[object]
  for ($i = 0; $i -lt $b.t.Count; $i++) {
    $ts = [DateTimeOffset]::FromUnixTimeSeconds([long]$b.t[$i]).ToOffset($VN)
    $out.Add([pscustomobject]@{ k = [long]$ts.ToString('yyyyMMddHHmm'); day = [int]$ts.ToString('yyyyMMdd'); hm = [int]$ts.ToString('HHmm'); start = $ts; o = [double]$b.o[$i]; h = [double]$b.h[$i]; l = [double]$b.l[$i]; c = [double]$b.c[$i] })
  }
  return $out
}
# nến đã đóng: nến thường đóng sau 15 phút; nến ATC 14:45 coi là đóng từ 14:46
function Is-Closed($bar, [DateTimeOffset]$now) { if ($bar.hm -ge 1445) { return $now -ge $bar.start.AddMinutes(1) } return $now -ge $bar.start.AddMinutes(15) }

# ---------- mô phỏng phiên theo luật bot ----------
function Invoke-Day($F, $U, [int]$Day) {
  $um = @{}; foreach ($x in $U) { $um[$x.k] = $x.c }
  $cnt = $F.Count; $Bars = $F
  for ($i = 0; $i -lt $cnt; $i++) {
    $b = $Bars[$i]
    $b | Add-Member -Force NoteProperty first ($i -eq 0 -or $Bars[$i - 1].day -ne $b.day)
    $b | Add-Member -Force NoteProperty last ($b.hm -ge 1445 -or ($i -lt $cnt - 1 -and $Bars[$i + 1].day -ne $b.day))
    $b | Add-Member -Force NoteProperty bas $(if ($um.ContainsKey($b.k)) { $b.c - $um[$b.k] } else { [double]::NaN })
  }
  # ATR 20 (Wilder)
  $atr = New-Object double[] $cnt; $a = 0.0
  for ($i = 0; $i -lt $cnt; $i++) {
    $tr = if ($i) { [Math]::Max($Bars[$i].h - $Bars[$i].l, [Math]::Max([Math]::Abs($Bars[$i].h - $Bars[$i - 1].c), [Math]::Abs($Bars[$i].l - $Bars[$i - 1].c))) } else { $Bars[$i].h - $Bars[$i].l }
    if ($i -lt 20) { $a += $tr / 20; $atr[$i] = if ($i -eq 19) { $a } else { [double]::NaN } } else { $a = ($a * 19 + $tr) / 20; $atr[$i] = $a }
  }
  # z của basis
  $z = New-Object double[] $cnt; $en = New-Object int[] $cnt; $ex = New-Object bool[] $cnt; $NN = $P.N
  for ($i = 0; $i -lt $cnt; $i++) {
    $z[$i] = [double]::NaN; if ($i -lt $NN) { continue }
    $s = 0.0; $q = 0.0; $k = 0
    for ($j = $i - $NN + 1; $j -le $i; $j++) { $v = $Bars[$j].bas; if (-not [double]::IsNaN($v)) { $s += $v; $q += $v * $v; $k++ } }
    if ($k -lt $NN * 0.8 -or [double]::IsNaN($Bars[$i].bas)) { continue }
    $m = $s / $k; $sd = [Math]::Sqrt([Math]::Max(0, $q / $k - $m * $m)); $zz = if ($sd) { ($Bars[$i].bas - $m) / $sd } else { 0 }; $z[$i] = $zz
    if ($zz -gt $P.t) { $en[$i] = -1 } elseif ($zz -lt -$P.t) { $en[$i] = 1 }
    if ([Math]::Abs($zz) -lt 0.25) { $ex[$i] = $true }
  }
  $from = -1; for ($i = 0; $i -lt $cnt; $i++) { if ($Bars[$i].day -eq $Day) { $from = $i; break } }
  $ev = New-Object System.Collections.Generic.List[object]
  if ($from -lt 1) { return @{ ev = $ev; pos = $null; z = $null; atr = $null; bars = 0 } }
  # chạy từ phiên trước để biết chuỗi lệnh thua liên tiếp (nghỉ sau N lệnh thua), chỉ báo việc của phiên $Day
  $from0 = $from; if ($from -gt 1) { $d0 = $Bars[$from - 1].day; $from0 = $from - 1; while ($from0 -gt 1 -and $Bars[$from0 - 1].day -eq $d0) { $from0-- } }
  $MUL = $P.M; $fee = $P.cost / 2 * $MUL; $cash = $P.cap; $lastEq = $cash; $dayEq = $cash; $nT = 0; $halted = $false; $pos = $null; $streak = 0
  $fmt = { param($x) $x.ToString('N1', [Globalization.CultureInfo]'vi-VN') }
  for ($i = $from0; $i -lt $cnt; $i++) {
    $b = $Bars[$i]; $tm = '{0:00}:{1:00}' -f [Math]::Floor($b.hm / 100), ($b.hm % 100)
    if ($b.first) { if ($b.day -eq $Day) { $cash = $P.cap; $lastEq = $cash }; $dayEq = $lastEq; $nT = 0; $halted = $false; if ($P.lossPause -and $streak -ge $P.lossPause) { $streak = 0 } }
    if ($pos) {
      $room = [Math]::Max(0, $P.dayLoss * $dayEq + ($lastEq - $dayEq)); $capPx = $Bars[$i - 1].c - $pos.dir * $room / ($pos.N * $MUL)
      $eff = if ($pos.dir -gt 0) { [Math]::Max($pos.stop, $capPx) } else { [Math]::Min($pos.stop, $capPx) }
      $hit = if ($pos.dir -gt 0) { $b.l -le $eff } else { $b.h -ge $eff }
      $closed = $false
      if ($hit) {
        $why = if ($eff -eq $capPx -and $capPx -ne $pos.stop) { 'day' } elseif ($pos.moved) { 'trail' } else { 'stop' }
        if ($why -eq 'day') { $halted = $true }
        $px = if ($pos.dir -gt 0) { [Math]::Min($b.o, $eff) } else { [Math]::Max($b.o, $eff) }; $closed = $true
      } else {
        $pos.ext = if ($pos.dir -gt 0) { [Math]::Max($pos.ext, $b.h) } else { [Math]::Min($pos.ext, $b.l) }
        $oldStop = $pos.stop
        if (-not [double]::IsNaN($atr[$i])) { $kT = $P.kT; if ($P.tr2At -and $pos.dir * ($pos.ext - $pos.entry0) -ge $P.tr2At * $pos.d0) { $kT = $P.tr2K }; $tt = $pos.ext - $pos.dir * $kT * $atr[$i]; if (($pos.dir -gt 0 -and $tt -gt $pos.stop) -or ($pos.dir -lt 0 -and $tt -lt $pos.stop)) { $pos.stop = $tt; $pos.moved = $true } }
        if ($b.last) { $why = 'eod'; $px = $b.c; $closed = $true }
        elseif ($ex[$i]) { $why = 'sig'; $px = $b.c; $closed = $true }
        elseif ($P.pyr -gt $pos.adds -and $b.hm -lt $P.cut -and -not [double]::IsNaN($atr[$i]) -and $pos.dir * ($b.c - $pos.lastAdd) -ge $P.pyrStep * $atr[$i]) {
          $E = $cash + $pos.dir * ($b.c - $pos.entry) * $pos.N * $MUL
          $roomN = [Math]::Floor($E * $P.marUse / ($b.c * $MUL * $P.mar)) - $pos.N
          $add = [Math]::Min($roomN, [Math]::Max(1, [Math]::Round($pos.N0 * $P.pyrFrac)))
          if ($add -ge 1) {
            $pos.entry = ($pos.entry * $pos.N + $b.c * $add) / ($pos.N + $add); $pos.N += $add; $cash -= $fee * $add; $pos.adds++; $pos.lastAdd = $b.c
            $tt = $b.c - $pos.dir * $P.kS * $atr[$i]; if (($pos.dir -gt 0 -and $tt -gt $pos.stop) -or ($pos.dir -lt 0 -and $tt -lt $pos.stop)) { $pos.stop = $tt; $pos.moved = $true }
            $ev.Add(@{ key = "$($b.k)-add"; bar = $b.k; title = "NHỒI LỆNH lần $($pos.adds): +$add HĐ $(if ($pos.dir -gt 0) { 'LONG' } else { 'SHORT' })"; text = "$tm · giá ~$(& $fmt $b.c) · tổng $($pos.N) HĐ, giá TB $(& $fmt $pos.entry) · DỜI CẮT LỖ cả vị thế về $(& $fmt $pos.stop)" })
            $oldStop = $pos.stop
          }
        }
        if (-not $closed -and [Math]::Abs($pos.stop - $oldStop) -ge 1) {
          $ev.Add(@{ key = "$($b.k)-trail"; bar = $b.k; title = "DỜI CẮT LỖ (trailing): $(& $fmt $pos.stop)"; text = "$tm · vị thế $(if ($pos.dir -gt 0) { 'LONG' } else { 'SHORT' }) $($pos.N) HĐ · giá $(& $fmt $b.c) · sửa lệnh dừng về $(& $fmt $pos.stop)" })
        }
      }
      if ($closed) {
        $net = $pos.dir * ($px - $pos.entry) * $pos.N * $MUL - $fee * $pos.N; $cash += $net; $pnl = $net - $pos.fees; $streak = if ($pnl -lt 0) { $streak + 1 } else { 0 }
        $W = @{ stop = 'Chạm cắt lỗ'; trail = 'Chạm trailing stop'; eod = 'Đóng ATC'; sig = 'Basis đã về bình thường, chốt'; day = 'CHẠM LỖ TỐI ĐA NGÀY, nghỉ hết hôm nay' }
        $ev.Add(@{ key = "$($b.k)-exit"; bar = $b.k; title = "THOÁT LỆNH: $($W[$why])"; text = "$tm · đóng $($pos.N) HĐ $(if ($pos.dir -gt 0) { 'LONG' } else { 'SHORT' }) ~$(& $fmt $px) · lãi/lỗ ước tính $(([Math]::Round($pnl / 1e6, 1)).ToString('N1', [Globalization.CultureInfo]'vi-VN')) triệu" })
        $pos = $null
      }
    }
    $s = $en[$i]
    if (-not $pos -and $s -ne 0 -and -not $halted -and -not ($P.lossPause -and $streak -ge $P.lossPause) -and $nT -lt $P.maxT -and -not $b.last -and $b.hm -lt $P.cut -and ($P.dir -eq 0 -or $P.dir -eq $s) -and -not [double]::IsNaN($atr[$i])) {
      $dist = $P.kS * $atr[$i]; $E = $cash
      $rg = Get-Regime $b.day; $rm = if ($rg -and $rg.xu -and $rg.bd -and $P.regCut) { $P.regCut } else { 1 }
      $nC = [Math]::Min([Math]::Floor($E * $P.risk * $rm / ($dist * $MUL)), [Math]::Floor($E * $P.marUse / ($b.c * $MUL * $P.mar)))
      if ($nC -ge 1) {
        $cash -= $fee * $nC; $nT++
        $pos = @{ dir = $s; N = $nC; N0 = $nC; fees = $fee * $nC; adds = 0; lastAdd = $b.c; entry = $b.c; stop = $b.c - $s * $dist; ext = $b.c; moved = $false; entry0 = $b.c; d0 = $dist }
        $nextAdd = $b.c + $s * $P.pyrStep * $atr[$i]
        $ev.Add(@{ key = "$($b.k)-entry"; bar = $b.k; title = "VÀO $(if ($s -gt 0) { 'LONG' } else { 'SHORT' }) $nC HĐ VN30F1M"; text = "$tm · giá ~$(& $fmt $b.c) · CẮT LỖ $(& $fmt $pos.stop) · basis lệch z=$($z[$i].ToString('N2')) · nhồi nếu giá tới $(& $fmt $nextAdd) · đóng muộn nhất ở ATC$(if ($rg) { " · thị trường $($rg.name)$(if ($rm -ne 1) { ', đánh ' + ($rm * 100) + '% khối lượng' })" })" })
      }
    }
    $lastEq = $cash + $(if ($pos) { $pos.dir * ($b.c - $pos.entry) * $pos.N * $MUL } else { 0 })
  }
  $ev = @($ev | Where-Object { [Math]::Floor([double]$_.bar / 1e4) -eq $Day })
  return @{ ev = $ev; pos = $pos; z = $z[$cnt - 1]; atr = $atr[$cnt - 1]; last = $Bars[$cnt - 1]; eq = $lastEq; dayEq = $dayEq; halted = $halted }
}

# ---------- giai đoạn thị trường (chỉ dùng dữ liệu tới phiên trước ngày $D) ----------
# XU = hiệu suất giá 20 phiên > 0,3 (đang có xu hướng); BIEN_DONG = biến động 20 phiên cao hơn 60% các lần đo trong ~1 năm
$Script:DailyC = $null; $Script:RegCache = @{}
function Get-Regime([int]$D) {
  if ($Script:RegCache.ContainsKey($D)) { return $Script:RegCache[$D] }
  if (-not $Script:DailyC) { $b = Get-Bars 'VN30F1M' 'ONE_DAY' 700 ((Now-VN).ToUnixTimeSeconds()); if (-not $b) { return $null }
    $Script:DailyC = @(for ($i = 0; $i -lt $b.t.Count; $i++) { [pscustomobject]@{ d = [int][DateTimeOffset]::FromUnixTimeSeconds([long]$b.t[$i]).ToOffset($VN).ToString('yyyyMMdd'); c = [double]$b.c[$i] } }) }
  $c = @($Script:DailyC | Where-Object { $_.d -lt $D } | ForEach-Object { $_.c }); $j = $c.Count - 1; if ($j -lt 251) { return $null }
  $path = 0.0; for ($k = $j - 19; $k -le $j; $k++) { $path += [Math]::Abs($c[$k] - $c[$k - 1]) }; $er = if ($path) { [Math]::Abs($c[$j] - $c[$j - 20]) / $path } else { 0 }
  $rv = { param($k0) $s = 0.0; $q = 0.0; for ($k = $k0 - 19; $k -le $k0; $k++) { $r = [Math]::Log($c[$k] / $c[$k - 1]); $s += $r; $q += $r * $r }; [Math]::Sqrt([Math]::Max(0.0, $q / 20 - ($s / 20) * ($s / 20))) }
  $v = & $rv $j; $below = 0; $tot = 0; for ($k = $j - 230; $k -lt $j; $k += 5) { $tot++; if ((& $rv $k) -lt $v) { $below++ } }
  $x = @{ er = $er; vp = $below / $tot; xu = ($er -gt 0.3); bd = ($below / $tot -gt 0.6) }
  $x.name = "$(if ($x.xu) { 'có xu hướng' } else { 'đi ngang' }), $(if ($x.bd) { 'biến động mạnh' } else { 'biến động êm' })"
  $Script:RegCache[$D] = $x; return $x
}

# ---------- động cơ xu hướng ngày ----------
function Get-TrendNow([long]$To) {
  $b = Get-Bars 'VN30F1M' 'ONE_DAY' 400 $To; if (-not $b) { return $null }
  $c = @($b.c | ForEach-Object { [double]$_ }); $n = $c.Count
  $ema = { param($a, $k) $o = New-Object double[] $a.Count; $q = 2 / ($k + 1); $e = $a[0]; for ($i = 0; $i -lt $a.Count; $i++) { if ($i) { $e = $a[$i] * $q + $e * (1 - $q) }; $o[$i] = if ($i -ge $k - 1) { $e } else { [double]::NaN } }; , $o }
  $f = & $ema $c 5; $s = & $ema $c 35; $md = New-Object double[] $n; for ($i = 0; $i -lt $n; $i++) { $md[$i] = $f[$i] - $s[$i] }
  $md0 = @($md | ForEach-Object { if ([double]::IsNaN($_)) { 0 } else { $_ } }); $sg = & $ema $md0 5
  $L = $n - 1; $sma = ($c[($L - 199)..$L] | Measure-Object -Average).Average
  $raw = if ($md[$L] -gt $sg[$L]) { 1 } elseif ($c[$L] -lt $sma) { -0.5 } else { 0 }
  $r = @(); for ($j = $L - 19; $j -le $L; $j++) { $r += $c[$j] / $c[$j - 1] - 1 }; $m = ($r | Measure-Object -Average).Average
  $sd = [Math]::Sqrt((($r | ForEach-Object { ($_ - $m) * ($_ - $m) }) | Measure-Object -Sum).Sum / 20) * [Math]::Sqrt(250)
  $pp = if ($sd) { $raw * [Math]::Min(1.5, 0.15 / $sd) } else { 0 }
  $nC = [Math]::Floor([Math]::Abs($pp) * $P.cap / ($c[$L] * $P.M))
  return @{ raw = $raw; p = $pp; n = $nC; price = $c[$L]; sma = $sma; up = ($md[$L] -gt $sg[$L]) }
}

# ---------- một lượt kiểm tra ----------
$Sent = @{}
function Get-Prio([string]$key) { if ($key -like '*-trail') { 3 } elseif ($key -like '*-entry' -or $key -like '*-exit') { 5 } else { 4 } }
function Invoke-Check([DateTimeOffset]$now, [int]$Day, [bool]$Quiet) {
  $to = $now.ToUnixTimeSeconds()
  $F = Get-Bars 'VN30F1M' 'FIFTEEN_MINUTES' 400 $to; $U = Get-Bars 'VN30' 'FIFTEEN_MINUTES' 400 $to
  if (-not $F -or -not $U) { Write-Log $Day 'Không lấy được dữ liệu Vietcap, thử lại sau.'; return $null }
  $F = @(Convert-15 $F | Where-Object { Is-Closed $_ $now }); $U = @(Convert-15 $U | Where-Object { Is-Closed $_ $now })
  $R = Invoke-Day $F $U $Day
  foreach ($e in $R.ev) {
    if ($Sent.ContainsKey($e.key)) { continue }
    $Sent[$e.key] = 1
    if ($Quiet) { Write-Host "$($e.title) | $($e.text)" } else { Write-Log $Day "$($e.title) | $($e.text)"; Show-Toast $e.title $e.text (Get-Prio $e.key) }
  }
  return $R
}
function Get-State($R) { if ($R.pos) { "Đang $(if ($R.pos.dir -gt 0) { 'LONG' } else { 'SHORT' }) $($R.pos.N) HĐ, giá TB $([Math]::Round($R.pos.entry, 1)), cắt lỗ $([Math]::Round($R.pos.stop, 1))" } elseif ($R.halted) { 'Đã chạm lỗ tối đa ngày, nghỉ hết hôm nay' } else { 'Không có vị thế' } }

# ---------- chế độ chạy lại phiên cũ ----------
if ($Replay) {
  $d = [DateTime]::ParseExact($Replay, 'yyyyMMdd', $null); $end = New-Object DateTimeOffset($d.Year, $d.Month, $d.Day, 15, 0, 0, $VN)
  Write-Host "Chạy lại phiên $Replay với vốn $($Cfg.von_trieu) triệu:"; $null = Invoke-Check $end ([int]$Replay) $true
  return
}

# ---------- thử thông báo: gửi 1 tin kèm tóm tắt phiên gần nhất (kiểm tra luôn việc lấy dữ liệu) ----------
if ($TestToast) {
  $now = Now-VN; $b = Get-Bars 'VN30F1M' 'ONE_DAY' 3 $now.ToUnixTimeSeconds()
  $last = if ($b) { [int][DateTimeOffset]::FromUnixTimeSeconds([long]$b.t[-1]).UtcDateTime.ToString('yyyyMMdd') } else { 0 }
  $sum = 'Không lấy được dữ liệu Vietcap.'
  if ($last) {
    $d = [DateTime]::ParseExact("$last", 'yyyyMMdd', $null); $end = New-Object DateTimeOffset($d.Year, $d.Month, $d.Day, 15, 0, 0, $VN)
    if ($end -gt $now) { $end = $now }
    $Sent = @{}; $F = Get-Bars 'VN30F1M' 'FIFTEEN_MINUTES' 400 $end.ToUnixTimeSeconds(); $U = Get-Bars 'VN30' 'FIFTEEN_MINUTES' 400 $end.ToUnixTimeSeconds()
    if ($F -and $U) { $R = Invoke-Day @(Convert-15 $F | Where-Object { Is-Closed $_ $end }) @(Convert-15 $U | Where-Object { Is-Closed $_ $end }) $last
      $sum = "Phiên $($d.ToString('dd/MM')): " + $(if ($R.ev.Count) { ($R.ev | Where-Object { $_.key -notlike '*-trail' } | ForEach-Object { $_.title }) -join ' → ' } else { 'bot không vào lệnh' }) }
  }
  Show-Toast 'Bot VN30F1M: thông báo thử' "Kết nối thành công. $sum" 3; Write-Host "Đã gửi thông báo thử. $sum"; return
}

# ---------- sổ quỹ: ghi kết quả mô phỏng của phiên vào canh-bao/so-quy.csv (mỗi ngày 1 dòng) ----------
if ($Ledger) {
  $now = Now-VN; $Day = if ($Ledger -eq 'hom-nay') { [int]$now.ToString('yyyyMMdd') } else { [int]$Ledger }
  $file = Join-Path $PSScriptRoot 'so-quy.csv'
  $head = 'ngay,so_lenh,lai_lo_bot_trieu,lai_lo_bot_pct,chi_tiet,gia_dong,xu_huong,xu_huong_hd,thuc_te_trieu,ghi_chu'
  if (-not (Test-Path $file)) { [IO.File]::WriteAllText($file, "$head`n", (New-Object Text.UTF8Encoding($false))) }
  if ((Get-Content $file -Encoding utf8) -match "^$Day,") { Write-Host "Sổ quỹ đã có ngày $Day."; return }
  $d = [DateTime]::ParseExact("$Day", 'yyyyMMdd', $null); $end = New-Object DateTimeOffset($d.Year, $d.Month, $d.Day, 15, 0, 0, $VN)
  if ($end -gt $now) { $end = $now }
  $F = Get-Bars 'VN30F1M' 'FIFTEEN_MINUTES' 400 $end.ToUnixTimeSeconds(); $U = Get-Bars 'VN30' 'FIFTEEN_MINUTES' 400 $end.ToUnixTimeSeconds()
  if (-not $F -or -not $U) { Write-Host 'Không lấy được dữ liệu, không ghi sổ.'; return }
  $R = Invoke-Day @(Convert-15 $F | Where-Object { Is-Closed $_ $end }) @(Convert-15 $U | Where-Object { Is-Closed $_ $end }) $Day
  if (-not $R.last -or $R.last.day -ne $Day) { Write-Host "Không có phiên ngày $Day (nghỉ lễ?), không ghi sổ."; return }
  $pnl = $R.eq - $P.cap
  $nE = @($R.ev | Where-Object { $_.key -like '*-entry' }).Count
  $det = (($R.ev | Where-Object { $_.key -notlike '*-trail' } | ForEach-Object { ($_.text -split ' · ')[0] + ' ' + $_.title }) -join ' | ') -replace '[",\r\n]', ' '
  $T = Get-TrendNow $end.ToUnixTimeSeconds()
  $tr = if (-not $T) { '' } elseif ($T.raw -gt 0) { 'LONG' } elseif ($T.raw -lt 0) { 'SHORT_NUA' } else { 'DUNG_NGOAI' }
  $inv = [Globalization.CultureInfo]::InvariantCulture
  $row = '{0},{1},{2},{3},"{4}",{5},{6},{7},,' -f $Day, $nE, ([Math]::Round($pnl / 1e6, 2)).ToString($inv), ([Math]::Round($pnl / $P.cap * 100, 2)).ToString($inv), $det, $R.last.c, $tr, $(if ($T) { $T.n } else { '' })
  [IO.File]::AppendAllText($file, "$row`n", (New-Object Text.UTF8Encoding($false)))
  Write-Host "Đã ghi sổ quỹ: $row"; return
}

# ---------- chạy trong phiên ----------
$now = Now-VN; $Day = [int]$now.ToString('yyyyMMdd'); $startHm = [int]$now.ToString('HHmm')
if ($now.DayOfWeek -in 'Saturday', 'Sunday') { Write-Host 'Hôm nay không có phiên.'; return }
Write-Log $Day "Bắt đầu báo tín hiệu VN30F1M đến $Until. Vốn $($Cfg.von_trieu) triệu, rủi ro $($Cfg.rui_ro_moi_lenh_pct)%/lệnh, lỗ tối đa $($Cfg.lo_toi_da_ngay_pct)%/ngày."
$gotToday = $false; $warnedAtc = $false; $warnedPx = @{}; $lastBar = 0; $first = $true
while ($true) {
  $now = Now-VN; $hm = [int]$now.ToString('HHmm')
  if ($hm -ge $Until) { break }
  if ($hm -ge 845) {
    # lượt đầu: những việc đã xảy ra trước khi bật thì không báo lại từng cái, chỉ gửi trạng thái hiện tại
    $R = Invoke-Check $now $Day $first
    if ($R -and $R.last -and $R.last.day -eq $Day) {
      $gotToday = $true; $st = Get-State $R
      if ($first) { Show-Toast "Bot VN30F1M đang theo dõi ($(if ($hm -lt 1200) { 'phiên sáng' } else { 'phiên chiều' }))" "Nến gần nhất $('{0:00}:{1:00}' -f [Math]::Floor($R.last.hm / 100), ($R.last.hm % 100)), giá $($R.last.c). $st." 2 }
      if ($R.last.k -ne $lastBar) { $lastBar = $R.last.k; Write-Log $Day ("Nến {0:0000} đóng: giá {1}, z basis {2:N2}, ATR {3:N1}. {4}" -f $R.last.hm, $R.last.c, $R.z, $R.atr, $st) }
      if ($R.pos -and $hm -ge 1425 -and -not $warnedAtc) { $warnedAtc = $true; Show-Toast 'CHUẨN BỊ ĐÓNG LỆNH ATC' "$st. Đặt lệnh ATC để đóng toàn bộ trước 14:45, bot không giữ qua đêm." 5; Write-Log $Day 'Nhắc đóng ATC.' }
      if ($R.pos) {
        $live = Get-Bars 'VN30F1M' 'ONE_MINUTE' 2 $now.ToUnixTimeSeconds()
        if ($live) { $px = [double]$live.c[-1]; $hitNow = if ($R.pos.dir -gt 0) { $px -le $R.pos.stop } else { $px -ge $R.pos.stop }
          $key = [Math]::Round($R.pos.stop, 1)
          if ($hitNow -and -not $warnedPx.ContainsKey($key)) { $warnedPx[$key] = 1; Show-Toast 'GIÁ ĐÃ CHẠM MỨC CẮT LỖ' "Giá $px, mức cắt lỗ $key. Kiểm tra lệnh dừng đã khớp chưa." 5; Write-Log $Day "Giá $px chạm cắt lỗ $key." } }
      }
    }
    $first = $false
    $wait = if ($startHm -lt 1200) { 930 } else { 1330 }
    if (-not $gotToday -and $hm -ge $wait) { Write-Log $Day 'Không thấy dữ liệu phiên hôm nay (có thể là ngày nghỉ). Dừng.'; return }
  }
  if ($Once) { break }
  Start-Sleep -Seconds (60 - (Now-VN).Second + 5)
}
# cuối phiên: động cơ xu hướng ngày
if ($Cfg.bao_dong_co_xu_huong_ngay -and $gotToday -and $Until -ge 1455) {
  Start-Sleep -Seconds 60
  $T = Get-TrendNow ((Now-VN).ToUnixTimeSeconds())
  if ($T) {
    $s = if ($T.raw -gt 0) { "LONG $($T.n) HĐ" } elseif ($T.raw -lt 0) { "SHORT $($T.n) HĐ (nửa vị thế)" } else { 'ĐỨNG NGOÀI' }
    $msg = "Giá $($T.price), MACD $(if ($T.up) { 'trên' } else { 'dưới' }) tín hiệu, giá $(if ($T.price -gt $T.sma) { 'trên' } else { 'dưới' }) SMA200 ($([Math]::Round($T.sma, 1))). Giữ qua đêm; chỉnh vị thế ở ATC hoặc đầu phiên mai."
    Show-Toast "Động cơ xu hướng ngày: $s" $msg 4; Write-Log $Day "Xu hướng ngày: $s. $msg"
  }
}
Write-Log $Day 'Hết lượt theo dõi.'