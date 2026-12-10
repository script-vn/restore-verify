<#
=====================================================================
 VERIFY-FILES.PS1  -  Kiểm tra bản restore của server KHÔNG có SQL (app / portal / file)
 run.ps1 tự chọn script này khi máy không có SQL Server. Chạy tay:
   powershell -ExecutionPolicy Bypass -File .\Verify-Files.ps1 -ExpectedBackupTime "2026-12-08 05:00"

 Tham số (bỏ trống thì script sẽ hỏi / tự tìm):
   -ExpectedBackupTime  Giờ của bản backup đang restore. Dùng để chấm ĐẠT/KHÔNG ĐẠT.
   -ToleranceHours      File mới nhất được phép cũ hơn giờ backup bao nhiêu giờ (mặc định 24).
   -Roots               Thư mục dữ liệu cần quét. Mặc định: tự tìm theo đường dẫn service ứng dụng + IIS.
   -Samples             Số file mẫu để đối chiếu với server chính (mặc định 10).
   -NoSafety            KHÔNG tắt Veeam/cloudbase-init/Zabbix/windows_exporter.

 Chỉ ĐỌC file. Thay đổi duy nhất: Stop + Disable các service có thể đụng hệ thống thật,
 và ghi 1 khoá đánh dấu HKLM:\SOFTWARE\RestoreVerify (để file đối chiếu nhận ra nếu bị chạy nhầm trên bản restore).
 Kết quả: thư mục RestoreCheck_<MÁY>_<giờ> trên Desktop (report.html, *.csv, doi-chieu-server-chinh.ps1)
=====================================================================
#>
[CmdletBinding()]
param(
    [Nullable[datetime]]$ExpectedBackupTime,
    [int]$ToleranceHours = 24,
    [string[]]$Roots,
    [int]$Samples = 10,
    [int]$MaxSampleMB = 200,
    [switch]$NoSafety,
    [switch]$Confirmed,          # run.ps1 da hoi xac nhan RESTORE
    [string]$Tag = '',            # hau to ten thu muc bao cao
    [string]$OutRoot = [Environment]::GetFolderPath('Desktop')
)
$ErrorActionPreference = 'Stop'
if (-not ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole('Administrators')) {
    Write-Host 'Can mo PowerShell bang "Run as administrator" roi chay lai.' -ForegroundColor Red; return
}
Write-Host ''
Write-Host '!!! Script nay TAT Veeam / cloudbase-init / Zabbix tren may dang chay. CHI chay tren SERVER RESTORE, KHONG chay tren server chinh.' -ForegroundColor Red
Write-Host "    May hien tai: $env:COMPUTERNAME  (che do: server KHONG co SQL - kiem tra theo FILE)" -ForegroundColor Yellow
if (-not $NoSafety -and -not $Confirmed -and (Read-Host 'Day la SERVER RESTORE? Go RESTORE de tiep tuc') -cne 'RESTORE') {
    Write-Host 'Da huy. Khong thay doi gi.' -ForegroundColor Yellow; return
}
$inv = [Globalization.CultureInfo]::InvariantCulture
if (-not $PSBoundParameters.ContainsKey('ExpectedBackupTime')) {
    while ($true) {
        $ans = Read-Host 'Gio cua ban backup dang restore (vd 2026-12-08 05:00) - Enter de bo qua'
        if (-not $ans) { break }
        $tmp = [datetime]::MinValue
        if ([datetime]::TryParse($ans, $inv, [Globalization.DateTimeStyles]::None, [ref]$tmp)) {
            $age = ((Get-Date) - $tmp).TotalDays
            if (($age -lt 0 -or $age -gt 120) -and (Read-Host ("Gio {0} cach hien tai {1:N0} ngay - dung khong? (y/N)" -f $tmp.ToString('yyyy-MM-dd HH:mm'), $age)) -notmatch '^(y|c)') { continue }
            $ExpectedBackupTime = $tmp; break
        }
        Write-Host 'Sai dinh dang, nhap lai theo kieu yyyy-MM-dd HH:mm' -ForegroundColor Yellow
    }
}
$checkedAt = Get-Date
$outDir = Join-Path $OutRoot ("RestoreCheck_{0}_{1}{2}" -f $env:COMPUTERNAME, $checkedAt.ToString('yyyyMMdd_HHmm'), $Tag)
New-Item -ItemType Directory -Path $outDir -Force | Out-Null
Start-Transcript -Path (Join-Path $outDir 'log.txt') | Out-Null

function Format-Dt($v) { if ($null -eq $v) { '' } elseif ($v -is [datetime]) { $v.ToString('yyyy-MM-dd HH:mm:ss') } else { [string]$v } }
function Enc($v) { [System.Net.WebUtility]::HtmlEncode((Format-Dt $v)) }
function SQ([string]$s) { "'" + $s.Replace("'", "''") + "'" }
function Format-Size([int64]$b) { if ($b -ge 1GB) { '{0:N1} GB' -f ($b / 1GB) } elseif ($b -ge 1MB) { '{0:N1} MB' -f ($b / 1MB) } else { '{0:N0} KB' -f [Math]::Ceiling($b / 1KB) } }
# SHA256 của đúng $Len byte đầu file (file log bị ghi thêm sau backup vẫn so khớp được phần đã có trong bản restore)
$hashFn = @'
function Get-PrefixHash([string]$Path, [int64]$Len) {
    $fs = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]'ReadWrite, Delete')
    try {
        $sha = [Security.Cryptography.SHA256]::Create()
        $buf = New-Object byte[] 1048576
        $left = $Len
        while ($left -gt 0) {
            $n = $fs.Read($buf, 0, [int][Math]::Min([int64]$buf.Length, $left))
            if ($n -le 0) { break }
            [void]$sha.TransformBlock($buf, 0, $n, $null, 0)
            $left -= $n
        }
        [void]$sha.TransformFinalBlock($buf, 0, 0)
        if ($left -gt 0) { return $null }
        [BitConverter]::ToString($sha.Hash).Replace('-', '')
    } finally { $fs.Dispose() }
}
'@
. ([scriptblock]::Create($hashFn))

# ---------------- 1. An toàn ----------------
$safety = @()
if (-not $NoSafety) {
    Write-Host '== [1] Tat service co the anh huong he thong that' -ForegroundColor Cyan
    $names = 'SQLSERVERAGENT', 'SQLAgent$*', 'Veeam*', 'cloudbase-init', 'windows_exporter', 'Zabbix*'
    foreach ($svc in @(Get-Service -Name $names -ErrorAction SilentlyContinue)) {
        $before = "$($svc.Status) / $($svc.StartType)"
        try { Stop-Service $svc.Name -Force -ErrorAction Stop } catch { Write-Warning "Khong stop duoc $($svc.Name): $_" }
        Set-Service $svc.Name -StartupType Disabled
        $a = Get-Service $svc.Name
        $safety += [pscustomobject]@{ Service = $svc.Name; Truoc = $before; Sau = "$($a.Status) / $($a.StartType)" }
    }
}
# Đánh dấu máy này là bản restore (file đối chiếu sẽ từ chối nếu bị chạy nhầm trên chính máy này)
$marker = [guid]::NewGuid().ToString()
try { New-Item 'HKLM:\SOFTWARE\RestoreVerify' -Force | Out-Null; Set-ItemProperty 'HKLM:\SOFTWARE\RestoreVerify' -Name Marker -Value $marker } catch { Write-Warning "Khong ghi duoc khoa danh dau: $_" }

# Lần khởi động ĐẦU TIÊN của bản restore (bỏ qua các lần khởi động lại trong lúc kiểm tra).
# Event log của bản restore = lịch sử server gốc tới giờ backup + các phiên chạy của bản restore.
function Get-RestoreBoot($Expected, [datetime]$LastBoot) {
    $boots = @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-Kernel-General'; Id = 12 } -ErrorAction SilentlyContinue | Sort-Object TimeCreated)
    $unclean = @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; Id = 6008 } -ErrorAction SilentlyContinue | ForEach-Object TimeCreated)
    $first = $null; $how = ''
    $isUnclean = { param($b) [bool]($unclean | Where-Object { $_ -ge $b -and $_ -le $b.AddMinutes(10) }) }
    if ($null -ne $Expected) {
        $cand = @($boots | Where-Object { $_.TimeCreated -gt ([datetime]$Expected).AddHours(-1) })
        $first = $cand | Where-Object { & $isUnclean $_.TimeCreated } | Select-Object -First 1
        $how = 'lần khởi động đầu tiên sau giờ backup khai báo có "tắt máy bất thường" (6008)'
        if (-not $first) { $first = $cand | Select-Object -First 1; $how = 'lần khởi động đầu tiên sau giờ backup khai báo' }
    }
    if (-not $first) {
        # bản backup được chụp khi máy đang chạy -> lần khởi động đầu của bản restore có event 6008 (tắt máy bất thường)
        $first = $boots | Where-Object { $b = $_.TimeCreated; $unclean | Where-Object { $_ -ge $b -and $_ -le $b.AddMinutes(10) } } | Select-Object -Last 1
        $how = 'lần khởi động sau "tắt máy bất thường" (event 6008) gần nhất'
    }
    if ($first) { $bt = $first.TimeCreated } else { $bt = $LastBoot; $how = 'lần khởi động hiện tại (không xác định được lần đầu)' }
    $prev = Get-WinEvent -FilterHashtable @{ LogName = 'System'; EndTime = $bt.AddSeconds(-30) } -MaxEvents 1 -ErrorAction SilentlyContinue
    [pscustomobject]@{ Boot = $bt; Snap = $(if ($prev) { $prev.TimeCreated } else { $null }); How = $how
                       LaterBoots = @($boots | Where-Object { $_.TimeCreated -gt $bt.AddMinutes(1) }).Count }
}

# ---------------- 2. Thông tin server ----------------
Write-Host '== [2] Thong tin server' -ForegroundColor Cyan
$os   = Get-CimInstance Win32_OperatingSystem
$boot = $os.LastBootUpTime
$ips  = (@(Get-NetIPAddress -AddressFamily IPv4 | Where-Object { $_.IPAddress -notlike '127.*' -and $_.IPAddress -notlike '169.254.*' }).IPAddress) -join ', '
$rb = Get-RestoreBoot $ExpectedBackupTime $boot
$restoreBoot = $rb.Boot; $snapTime = $rb.Snap
$cut = $restoreBoot.AddMinutes(-1)   # file sửa trước lần khởi động ĐẦU TIÊN của bản restore = file có trong bản backup

# ---------------- 3. Ứng dụng & thư mục dữ liệu ----------------
Write-Host '== [3] Tim ung dung va thu muc du lieu' -ForegroundColor Cyan
$sysRx   = '^[a-z]:\\(windows|programdata)\\'
$infraRx = 'veeam|zabbix|teamviewer|ultraviewer|virtio|qemu|spice agent|\\microsoft|\\windows (media player|mail|photo viewer|nt|defender|portable devices|sidebar)\\|\\common files\\|\\internet explorer\\|\\windowsapps\\|\\dotnet\\|windows defender|cloudbase|windows_exporter|vmware|google|mozilla'
$apps = @(Get-CimInstance Win32_Service | ForEach-Object {
    $exe = if ($_.PathName -match '^\s*"?([a-zA-Z]:\\[^"]*?\.exe)') { $Matches[1] } else { $null }
    if ($exe -and $exe -notmatch $sysRx -and $exe -notmatch $infraRx) {
        [pscustomobject]@{ Name = $_.Name; Display = $_.DisplayName; State = $_.State; StartMode = $_.StartMode; Exe = $exe }
    }
} | Sort-Object Exe)
$iis = @()
if (Get-Module -ListAvailable WebAdministration) {
    try { Import-Module WebAdministration -ErrorAction Stop
          $iis = @(Get-Website | ForEach-Object { [pscustomobject]@{ Name = $_.Name; State = $_.State; Path = [Environment]::ExpandEnvironmentVariables($_.PhysicalPath) } }) } catch { }
}
function Get-AppRoot([string]$exe) {
    $p = $exe -split '\\'
    if ($exe -match '^[a-z]:\\program files( \(x86\))?\\') { if ($p.Count -ge 4) { return ($p[0..2] -join '\') } }
    elseif ($p.Count -ge 3) { return ($p[0..1] -join '\') }
    $null
}
$rootSrc = 'chỉ định (-Roots)'
if (-not $Roots) {
    $Roots = @($apps | ForEach-Object { Get-AppRoot $_.Exe }) + @($iis | ForEach-Object Path) | Where-Object { $_ } | Select-Object -Unique
    $rootSrc = 'tự tìm theo service ứng dụng / IIS'
    if (-not $Roots) {
        $Roots = @(Get-CimInstance Win32_LogicalDisk -Filter 'DriveType=3' | Where-Object { $_.DeviceID -ne $env:SystemDrive } | ForEach-Object { $_.DeviceID + '\' })
        $rootSrc = 'không thấy service ứng dụng - quét các ổ dữ liệu'
    }
}
# bỏ thư mục con nếu đã có thư mục cha
$kept = @()
foreach ($r in @($Roots | ForEach-Object { $_.TrimEnd('\') + '\' } | Sort-Object Length)) {
    if (-not ($kept | Where-Object { $r.StartsWith($_, [StringComparison]::OrdinalIgnoreCase) })) { $kept += $r }
}
$Roots = $kept
$excl = '\.(tmp|lck|lock|pid|etl)$'
$all = New-Object System.Collections.Generic.List[object]
$rootStats = @()
foreach ($r in $Roots) {
    if (-not (Test-Path -LiteralPath $r)) { $rootStats += [pscustomobject]@{ Root = $r; Files = 'không tồn tại' }; continue }
    Write-Host "   Quet $r ..."
    $n = 0
    foreach ($f in Get-ChildItem -LiteralPath $r -Recurse -File -Force -ErrorAction SilentlyContinue) {
        $n++
        if ($f.Length -gt 0 -and $f.LastWriteTime -le $cut -and $f.Name -notmatch $excl) { $all.Add($f) }
    }
    $rootStats += [pscustomobject]@{ Root = $r; Files = $n }
}
$sorted = @($all | Sort-Object LastWriteTime -Descending)
$latest = $sorted | Select-Object -First 1
$folders = @($all | Group-Object DirectoryName | ForEach-Object {
    $top = $_.Group | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    [pscustomobject]@{ Folder = $_.Name; Files = $_.Count; Latest = $top.LastWriteTime; LatestFile = $top.Name }
} | Sort-Object Latest -Descending | Select-Object -First 15)

# ---------------- 4. File mẫu để đối chiếu ----------------
Write-Host '== [4] Chon file mau + tinh SHA256' -ForegroundColor Cyan
$picked = @(); $perDir = @{}
foreach ($f in $sorted) {
    if ($picked.Count -ge $Samples) { break }
    if ($f.Length -gt $MaxSampleMB * 1MB) { continue }
    if ($perDir[$f.DirectoryName] -ge 2) { continue }
    try { $h = Get-PrefixHash $f.FullName $f.Length } catch { continue }
    if (-not $h) { continue }
    $perDir[$f.DirectoryName] = [int]$perDir[$f.DirectoryName] + 1
    $picked += [pscustomobject]@{ Stt = $picked.Count + 1; Path = $f.FullName; Size = [int64]$f.Length; Modified = $f.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss'); Hash = $h }
}

$itemsTxt = ($picked | ForEach-Object { "    @{ Stt = $($_.Stt); Path = $(SQ $_.Path); Size = $($_.Size); Modified = '$($_.Modified)'; Hash = '$($_.Hash)' }" }) -join "`r`n"
$prodTpl = @'
# =====================================================================
#  DOI-CHIEU-SERVER-CHINH.PS1  -  chạy trên SERVER CHÍNH (chỉ ĐỌC file, không sửa gì)
#    powershell -ExecutionPolicy Bypass -File .\doi-chieu-server-chinh.ps1
#  Kiểm tra các file mẫu của bản restore có tồn tại trên server chính với cùng nội dung
#  (SHA256 của đúng số byte có trong bản restore) hay không.
#  ĐƯỢC DUYỆT = ít nhất 3 file khớp và không file nào khác nội dung.
# =====================================================================
$restoreHost = __HOST__
$restoreCut  = '__CUT__'
$marker      = '__MARKER__'
$items = @(
__ITEMS__
)
__HASHFN__
$here = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$mk = (Get-ItemProperty 'HKLM:\SOFTWARE\RestoreVerify' -Name Marker -ErrorAction SilentlyContinue).Marker
if ($mk -eq $marker) {
    Write-Host '!!! DANG CHAY TREN CHINH BAN RESTORE - ket qua KHONG hop le. Hay chep file nay sang SERVER CHINH roi chay.' -ForegroundColor Red
    return
}
$res = foreach ($it in $items) {
    $prodSize = ''; $prodMod = ''; $err = $null; $h = $null
    if (-not (Test-Path -LiteralPath $it.Path)) { $kq = 'KHÔNG CÓ trên server chính'; $cls = 'missing' }
    else {
        $f = Get-Item -LiteralPath $it.Path -Force
        $prodSize = $f.Length; $prodMod = $f.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')
        try { $h = Get-PrefixHash $it.Path ([int64]$it.Size) } catch { $err = $_.Exception.Message }
        if ($err) { $kq = "LỖI ĐỌC: $err"; $cls = 'err' }
        elseif ($h -eq $it.Hash) { $cls = 'ok'; $kq = if ($f.Length -eq [int64]$it.Size) { 'KHỚP - giống hệt' } else { 'KHỚP - server chính ghi thêm sau backup' } }
        elseif ($prodMod -gt $it.Modified) { $kq = 'ĐÃ SỬA SAU BACKUP (không tính)'; $cls = 'changed' }
        else { $kq = 'KHÁC NỘI DUNG'; $cls = 'bad' }
    }
    [pscustomobject]@{ Stt = $it.Stt; File = $it.Path; ModRestore = $it.Modified; ModProd = $prodMod; SizeRestore = $it.Size; SizeProd = $prodSize; KetQua = $kq; Cls = $cls }
}
$res = @($res)
$ok  = @($res | Where-Object Cls -eq 'ok').Count
$bad = @($res | Where-Object Cls -eq 'bad').Count
$need = [Math]::Min(3, $res.Count)
if ($bad -gt 0) { $v = 'KHÔNG ĐẠT'; $va = 'KHONG DAT'; $vc = '#cf222e'; $fc = 'Red' }
elseif ($res.Count -gt 0 -and $ok -ge $need) { $v = 'ĐƯỢC DUYỆT'; $va = 'DUOC DUYET'; $vc = '#1a7f37'; $fc = 'Green' }
else { $v = 'KHÔNG ĐỦ BẰNG CHỨNG'; $va = 'KHONG DU BANG CHUNG'; $vc = '#9a6700'; $fc = 'Yellow' }
$ipNow = (@(Get-NetIPAddress -AddressFamily IPv4 -ErrorAction SilentlyContinue | Where-Object { $_.IPAddress -notlike '127.*' -and $_.IPAddress -notlike '169.254.*' }).IPAddress) -join ', '
$now = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
Write-Host ''
Write-Host "DOI CHIEU ban restore '$restoreHost' voi SERVER CHINH $env:COMPUTERNAME ($ipNow) luc $now" -ForegroundColor Cyan
Write-Host "KET LUAN: $va  (khop $ok / $($res.Count) file, khac noi dung: $bad)" -ForegroundColor $fc
$lbl = @{ ok = 'KHOP'; changed = 'DA SUA SAU BACKUP'; bad = 'KHAC NOI DUNG'; missing = 'KHONG CO'; err = 'LOI DOC' }
$res | Select-Object Stt, @{n='Ket qua';e={$lbl[$_.Cls]}}, ModRestore, ModProd, File | Format-Table -AutoSize -Wrap | Out-Host
function E($s) { [System.Net.WebUtility]::HtmlEncode([string]$s) }
$rows = ($res | ForEach-Object {
    $c = @{ ok = '#dafbe1'; bad = '#ffebe9'; err = '#ffebe9'; changed = '#fff8c5'; missing = '#fff8c5' }[$_.Cls]
    "<tr style='background:$c'><td>$($_.Stt)</td><td>$(E $_.File)</td><td>$(E $_.ModRestore)</td><td>$(E $_.ModProd)</td><td>$(E $_.SizeRestore)</td><td>$(E $_.SizeProd)</td><td><b>$(E $_.KetQua)</b></td></tr>"
}) -join "`n"
$out = Join-Path $here ('ket-qua-doi-chieu_' + (Get-Date).ToString('yyyyMMdd_HHmm') + '.html')
@"
<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8"><title>Đối chiếu server chính</title>
<style>body{font-family:Segoe UI,Arial;font-size:13px;margin:24px}table{border-collapse:collapse;width:100%}th,td{border:1px solid #d0d7de;padding:4px 6px;text-align:left;vertical-align:top}th{background:#f6f8fa}
.v{display:inline-block;padding:6px 16px;color:#fff;font-size:18px;font-weight:700;border-radius:4px;background:$vc}</style></head><body>
<h1 style="font-size:20px">KẾT QUẢ ĐỐI CHIẾU BẢN RESTORE VỚI SERVER CHÍNH</h1>
<p>Chạy trên: <b>$(E $env:COMPUTERNAME)</b> ($(E $ipNow)) &nbsp;|&nbsp; Lúc: <b>$now</b> &nbsp;|&nbsp; Bản restore: <b>$(E $restoreHost)</b>, file sửa trước <b>$restoreCut</b></p>
<p><span class="v">KẾT LUẬN: $v</span> &nbsp; Khớp <b>$ok / $($res.Count)</b> file, khác nội dung: <b>$bad</b></p>
<table><tr><th>#</th><th>File</th><th>Sửa lúc (restore)</th><th>Sửa lúc (server chính)</th><th>Byte (restore)</th><th>Byte (server chính)</th><th>Kết quả</th></tr>
$rows
</table>
<p><small>So SHA256 của đúng số byte có trong bản restore. "Ghi thêm sau backup" = phần đầu file trên server chính giống hệt bản restore, sau đó server chính ghi tiếp (log).
"Đã sửa sau backup" = file bị ghi đè sau giờ backup nên không dùng làm bằng chứng. ĐƯỢC DUYỆT = ít nhất $need file khớp và không file nào khác nội dung.</small></p>
</body></html>
"@ | Out-File $out -Encoding utf8
Write-Host "Da luu: $out  (chep file nay ve thu muc RestoreCheck_* cua server - lenh gop tu dua vao bao cao, khong can chup man hinh)" -ForegroundColor Green
Start-Process $out
'@
$prodPs = $prodTpl.Replace('__HOST__', (SQ $env:COMPUTERNAME)).Replace('__CUT__', (Format-Dt $cut)).Replace('__MARKER__', $marker).Replace('__ITEMS__', $itemsTxt).Replace('__HASHFN__', $hashFn)
[IO.File]::WriteAllText((Join-Path $outDir 'doi-chieu-server-chinh.ps1'), ($prodPs -replace "`r?`n", "`r`n"), (New-Object Text.UTF8Encoding $true))

# ---------------- 5. Kết luận ----------------
$reasons = @()
if (-not $latest) { $reasons += 'Không tìm thấy file dữ liệu nào trong thư mục ứng dụng' }
$stopped = @($apps | Where-Object { $_.StartMode -eq 'Auto' -and $_.State -ne 'Running' })
if ($reasons.Count) { $verdict = 'KHÔNG ĐẠT' }
elseif ($null -ne $ExpectedBackupTime) {
    $minOk = $ExpectedBackupTime.AddHours(-$ToleranceHours)
    if ($latest.LastWriteTime -ge $minOk) { $verdict = 'ĐẠT' }
    else { $verdict = 'KHÔNG ĐẠT'; $reasons += "File mới nhất ($(Format-Dt $latest.LastWriteTime)) cũ hơn mốc cho phép ($(Format-Dt $minOk))" }
} else { $verdict = 'CẦN ĐỐI CHIẾU'; $reasons += 'Chưa nhập giờ backup, cần đối chiếu tay với giờ của bản backup' }
if ($stopped.Count) { $reasons += 'Ghi chú: service tự chạy nhưng đang dừng: ' + (($stopped | ForEach-Object Name) -join ', ') }
if ($null -ne $ExpectedBackupTime -and $snapTime -and $snapTime -gt $ExpectedBackupTime.AddHours(2)) {
    if ($verdict -eq 'ĐẠT') { $verdict = 'CẦN ĐỐI CHIẾU' }
    $reasons += "Thời điểm chụp ($(Format-Dt $snapTime)) mới hơn giờ backup khai báo ($(Format-Dt $ExpectedBackupTime)) - kiểm tra lại giờ của bản backup"
}
if ($null -ne $ExpectedBackupTime -and $latest -and $latest.LastWriteTime -gt $ExpectedBackupTime.AddHours(2)) {
    if ($verdict -eq 'ĐẠT') { $verdict = 'CẦN ĐỐI CHIẾU' }
    $reasons += "File mới nhất ($(Format-Dt $latest.LastWriteTime)) mới hơn giờ backup khai báo - kiểm tra lại giờ của bản backup"
}
$color = @{ 'ĐẠT' = '#1a7f37'; 'KHÔNG ĐẠT' = '#cf222e'; 'CẦN ĐỐI CHIẾU' = '#9a6700' }[$verdict]

# ---------------- 6. Xuất báo cáo ----------------
$summary = [pscustomobject]@{
    Server = $env:COMPUTERNAME; SqlServerName = '(không có SQL - kiểm tra file)'; IP = $ips
    CheckedAt = Format-Dt $checkedAt; RestoreBoot = Format-Dt $restoreBoot; SnapshotPoint = Format-Dt $snapTime
    ExpectedBackup = Format-Dt $ExpectedBackupTime; LatestData = if ($latest) { Format-Dt $latest.LastWriteTime } else { '' }
    LatestSource = if ($latest) { $latest.FullName } else { '' }; Databases = '-'
    Verdict = $verdict; Reasons = $reasons -join ' | '; CheckedBy = "$env:USERDOMAIN\$env:USERNAME"
}
$summary | Export-Csv (Join-Path $outDir 'summary.csv') -NoTypeInformation -Encoding UTF8
$folders | Export-Csv (Join-Path $outDir 'latest-folders.csv') -NoTypeInformation -Encoding UTF8
$picked  | Export-Csv (Join-Path $outDir 'sample-files.csv') -NoTypeInformation -Encoding UTF8

$appHtml = if ($apps.Count) { ($apps | ForEach-Object { "<tr><td>$(Enc $_.Name)</td><td>$(Enc $_.Display)</td><td>$(Enc $_.State)</td><td>$(Enc $_.StartMode)</td><td>$(Enc $_.Exe)</td></tr>" }) -join "`n" } else { '<tr><td colspan=5>Không có service ứng dụng</td></tr>' }
$iisHtml = if ($iis.Count) { '<p><b>IIS:</b> ' + (($iis | ForEach-Object { "$(Enc $_.Name) ($(Enc $_.State)) - $(Enc $_.Path)" }) -join '<br>') + '</p>' } else { '' }
$rootHtml = ($rootStats | ForEach-Object { "<tr><td>$(Enc $_.Root)</td><td class=n>$(Enc $_.Files)</td></tr>" }) -join "`n"
$folderHtml = if ($folders.Count) { ($folders | ForEach-Object { "<tr><td>$(Enc $_.Folder)</td><td class=n>$('{0:N0}' -f $_.Files)</td><td><b>$(Enc $_.Latest)</b></td><td>$(Enc $_.LatestFile)</td></tr>" }) -join "`n" } else { '<tr><td colspan=4>Không có file</td></tr>' }
$sampleHtml = if ($picked.Count) { ($picked | ForEach-Object { "<tr><td>$($_.Stt)</td><td>$(Enc $_.Path)</td><td><b>$(Enc $_.Modified)</b></td><td class=n>$(Format-Size $_.Size)</td><td><small>$($_.Hash.Substring(0,16))...</small></td><td class=blank></td></tr>" }) -join "`n" } else { '<tr><td colspan=6>Không chọn được file mẫu</td></tr>' }
$safeHtml = if ($safety.Count) { ($safety | ForEach-Object { "<tr><td>$(Enc $_.Service)</td><td>$(Enc $_.Truoc)</td><td>$(Enc $_.Sau)</td></tr>" }) -join "`n" } else { '<tr><td colspan=3>Không thực hiện (-NoSafety) hoặc không có service nào</td></tr>' }

$html = @"
<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8"><title>Biên bản kiểm tra restore - $(Enc $env:COMPUTERNAME)</title>
<style>
body{font-family:Segoe UI,Arial,sans-serif;font-size:13px;margin:24px;color:#1f2328}
h1{font-size:20px;margin:0 0 4px} h2{font-size:15px;margin:22px 0 6px;border-bottom:2px solid #d0d7de;padding-bottom:3px}
table{border-collapse:collapse;width:100%} th,td{border:1px solid #d0d7de;padding:4px 6px;vertical-align:top;text-align:left}
th{background:#f6f8fa} td.n{text-align:right} .kv td:first-child{width:260px;background:#f6f8fa;font-weight:600}
.verdict{display:inline-block;padding:6px 16px;color:#fff;font-size:18px;font-weight:700;border-radius:4px;background:$color}
.sign{margin-top:40px;display:flex;justify-content:space-around;text-align:center} .sign div{width:40%} td.blank{min-width:90px}
@media print{body{margin:10mm} h2{page-break-after:avoid} tr{page-break-inside:avoid}}
</style></head><body>
<h1>BIÊN BẢN KIỂM TRA KHÔI PHỤC BACKUP SERVER</h1>
<div>Ngày kiểm tra: <b>$(Enc $checkedAt)</b> &nbsp;|&nbsp; Người kiểm tra: <b>$(Enc $summary.CheckedBy)</b> &nbsp;|&nbsp; Loại: <b>server không có SQL - kiểm tra theo file</b></div>
<p><span class="verdict">KẾT LUẬN SƠ BỘ (trên bản restore): $verdict</span></p>
<p><b>Kết luận cuối cùng = kết quả chạy file đối chiếu trên SERVER CHÍNH (mục 4 + phụ lục ảnh).</b></p>
<p>$((($reasons | ForEach-Object { Enc $_ }) -join '<br>'))</p>

<h2>1. Thông tin server restore</h2>
<table class="kv">
<tr><td>Tên máy (Windows)</td><td>$(Enc $env:COMPUTERNAME)</td></tr>
<tr><td>IP</td><td>$(Enc $ips)</td></tr>
<tr><td>Hệ điều hành</td><td>$(Enc $os.Caption)</td></tr>
<tr><td>Khởi động lần đầu sau restore</td><td>$(Enc $restoreBoot) <small>($(Enc $rb.How); sau đó khởi động lại $($rb.LaterBoots) lần, lần gần nhất $(Enc $boot))</small></td></tr>
<tr><td>Thời điểm chụp backup (sự kiện Windows cuối cùng trước restore)</td><td><b>$(Enc $snapTime)</b></td></tr>
<tr><td>Giờ của bản backup (khai báo)</td><td>$(Enc $ExpectedBackupTime)</td></tr>
<tr><td>File mới nhất trong bản backup</td><td><b>$(Enc $summary.LatestData)</b> &nbsp; ($(Enc $summary.LatestSource))</td></tr>
<tr><td>Thư mục đã quét ($rootSrc)</td><td><table><tr><th>Thư mục</th><th>Số file</th></tr>$rootHtml</table></td></tr>
</table>

<h2>2. Ứng dụng trên server (bản restore khởi động được)</h2>
<table><tr><th>Service</th><th>Tên hiển thị</th><th>Trạng thái</th><th>Khởi động</th><th>Chương trình</th></tr>
$appHtml
</table>
$iisHtml
<p><small>Ứng dụng có thể báo lỗi kết nối database/thiết bị khác: bình thường, vì bản restore bị cô lập mạng.</small></p>

<h2>3. Bằng chứng dữ liệu mới nhất (15 thư mục có file mới nhất, chỉ tính file sửa trước $(Enc $cut))</h2>
<table><tr><th>Thư mục</th><th>Số file</th><th>File mới nhất lúc</th><th>Tên file</th></tr>
$folderHtml
</table>

<h2>4. Đối chiếu với server chính (bằng chứng độc lập)</h2>
<p>Các file dưới đây là file mới nhất của bản restore (tối đa 2 file mỗi thư mục, mỗi file &le; $MaxSampleMB MB) kèm SHA256.
Chép file <b>doi-chieu-server-chinh.ps1</b> (trong thư mục báo cáo) sang <b>SERVER CHÍNH</b>, chạy
<code>powershell -ExecutionPolicy Bypass -File .\doi-chieu-server-chinh.ps1</code>. Script kiểm tra từng file có tồn tại trên server chính
với cùng nội dung (SHA256 của đúng số byte trong bản restore). Ít nhất 3 file khớp và không file nào khác nội dung = <b>ĐƯỢC DUYỆT</b>.
Chép file <b>ket-qua-doi-chieu_*.html</b> mà script tạo ra về lại thư mục báo cáo này, lệnh gộp sẽ tự đưa vào báo cáo (không cần chụp màn hình).</p>
<table><tr><th>#</th><th>File</th><th>Sửa lúc</th><th>Dung lượng</th><th>SHA256</th><th>Server chính</th></tr>
$sampleHtml
</table>

<h2>5. Biện pháp an toàn đã áp dụng trên server restore</h2>
<table><tr><th>Service</th><th>Trước</th><th>Sau</th></tr>
$safeHtml
</table>
<p><small>Script chỉ đọc file, không sửa dữ liệu ứng dụng.</small></p>

<div class="sign"><div>Người kiểm tra<br><br><br><br>.............................</div><div>Người phê duyệt<br><br><br><br>.............................</div></div>
</body></html>
"@
$reportPath = Join-Path $outDir 'report.html'
$html | Out-File $reportPath -Encoding utf8
Stop-Transcript | Out-Null

Write-Host ''
Write-Host "KET LUAN SO BO (tren ban restore): $verdict - CHUA doi chieu server chinh   | File moi nhat: $(Format-Dt $latest.LastWriteTime)   | Snapshot: $(Format-Dt $snapTime)" -ForegroundColor Yellow
Write-Host "Bao cao: $reportPath" -ForegroundColor Green
Write-Host "Buoc tiep: chep doi-chieu-server-chinh.ps1 sang SERVER CHINH, chay: powershell -ExecutionPolicy Bypass -File .\doi-chieu-server-chinh.ps1" -ForegroundColor Green
Start-Process $reportPath
