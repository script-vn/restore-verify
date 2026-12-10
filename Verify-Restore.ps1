<#
=====================================================================
 VERIFY-RESTORE.PS1  -  Kiểm tra bản restore & xuất biên bản bằng chứng
 Chạy TRÊN SERVER RESTORE (PowerShell - Run as Administrator):

   Nhanh nhất (script tự hỏi thông tin):
     irm https://raw.githubusercontent.com/script-vn/restore-verify/main/run.ps1 | iex
   Hoặc chạy file với tham số:
     powershell -ExecutionPolicy Bypass -File .\Verify-Restore.ps1 -ExpectedBackupTime "2026-12-08 05:00"

 Tham số (bỏ trống thì script sẽ hỏi):
   -ExpectedBackupTime  Giờ của bản backup đang restore. Dùng để chấm ĐẠT/KHÔNG ĐẠT.
   -ToleranceHours      Dữ liệu mới nhất được phép cũ hơn giờ backup bao nhiêu giờ (mặc định 24).
   -SqlLogin            Đăng nhập SQL bằng user/pass thay vì Windows.
   -SqlInstance         Mặc định "." (instance mặc định trên máy). Named instance: ".\TEN".
   -CheckDb             Chạy thêm DBCC CHECKDB (PHYSICAL_ONLY) - RẤT LÂU với DB lớn, mặc định KHÔNG chạy.
   -NoSafety            KHÔNG tắt SQL Agent/Veeam/cloudbase-init (mặc định là CÓ tắt).

 Script CHỈ ĐỌC dữ liệu. Việc duy nhất nó thay đổi: Stop + Disable các service
 có thể đụng hệ thống thật (SQL Agent, Veeam, cloudbase-init, windows_exporter, Zabbix)
 và tạm dừng Database Mail. KHÔNG đụng UltraViewer.
 Kết quả: thư mục RestoreCheck_<MÁY>_<giờ> trên Desktop (report.html, *.csv, log.txt)
=====================================================================
#>
[CmdletBinding()]
param(
    [string]$SqlInstance = '.',
    [switch]$SqlLogin,
    [Nullable[datetime]]$ExpectedBackupTime,
    [int]$ToleranceHours = 24,
    [switch]$CheckDb,
    [switch]$NoSafety,
    [switch]$Confirmed,          # run.ps1 da hoi xac nhan RESTORE
    [string]$Tag = '',            # hau to ten thu muc bao cao
    [int]$TopColumns = 5,
    [int]$MaxColumnsPerDb = 40,
    [int64]$MaxScanRows = 100000,   # bảng không có index trên cột ngày: chỉ đọc nếu nhỏ hơn mức này
    [int]$CompareDays = 1,
    [int]$CompareTables = 12,
    [string]$OutRoot = [Environment]::GetFolderPath('Desktop')
)
$ErrorActionPreference = 'Stop'
if (-not ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole('Administrators')) {
    Write-Host 'Can mo PowerShell bang "Run as administrator" roi chay lai.' -ForegroundColor Red; return
}
Write-Host ''
Write-Host '!!! Script nay TAT SQL Agent / Veeam tren may dang chay. CHI chay tren SERVER RESTORE, KHONG chay tren server chinh.' -ForegroundColor Red
Write-Host "    May hien tai: $env:COMPUTERNAME" -ForegroundColor Yellow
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

# ---------------- Kết nối SQL ----------------
$csBase = "Data Source=$SqlInstance;Initial Catalog=master;Application Name=RestoreCheck;Connect Timeout=15;"
$script:sqlCred = $null
function Set-SqlLogin {
    $c = Get-Credential -Message 'Tai khoan SQL (sysadmin)'
    if (-not $c) { throw 'Chua nhap tai khoan SQL' }
    $c.Password.MakeReadOnly()
    $script:sqlCred = New-Object System.Data.SqlClient.SqlCredential($c.UserName, $c.Password)
    $script:cs = $csBase
}
if ($SqlLogin) { Set-SqlLogin } else { $script:cs = $csBase + 'Integrated Security=SSPI;' }

function Invoke-Q([string]$Sql, [string]$Db = 'master', [int]$Timeout = 120) {
    $conn = New-Object System.Data.SqlClient.SqlConnection($script:cs)
    if ($script:sqlCred) { $conn.Credential = $script:sqlCred }
    $conn.Open()
    try {
        $conn.ChangeDatabase($Db)
        $cmd = $conn.CreateCommand(); $cmd.CommandText = $Sql; $cmd.CommandTimeout = $Timeout
        $dt = New-Object System.Data.DataTable
        [void](New-Object System.Data.SqlClient.SqlDataAdapter($cmd)).Fill($dt)
        $dt.Rows
    } finally { $conn.Close() }
}
function Get-Val($v) { if ($null -eq $v -or $v -is [DBNull]) { $null } else { $v } }
function Format-Dt($v) { $v = Get-Val $v; if ($null -eq $v) { '' } elseif ($v -is [datetime]) { $v.ToString('yyyy-MM-dd HH:mm:ss') } else { [string]$v } }
function Enc($v) { [System.Net.WebUtility]::HtmlEncode((Format-Dt $v)) }
function Q([string]$n) { '[' + $n.Replace(']', ']]') + ']' }
# Biểu thức SQL cùng KIỂU với cột, biểu diễn giờ địa phương $dt (datetimeoffset -> gắn múi giờ của server)
function Get-LocalExpr([string]$T, [datetime]$dt) {
    $lit = "CONVERT(datetime2(0),'" + $dt.ToString('yyyy-MM-ddTHH:mm:ss') + "',126)"
    if ($T -like 'datetimeoffset*') { "TODATETIMEOFFSET($lit, DATEPART(TZOFFSET, SYSDATETIMEOFFSET()))" } else { "CONVERT($T, $lit)" }
}

# ---------------- 1. An toàn: tắt những thứ có thể đụng hệ thống thật ----------------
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
# Sự kiện cuối cùng của Windows TRƯỚC lần khởi động sau restore = thời điểm server gốc bị chụp backup
$rb = Get-RestoreBoot $ExpectedBackupTime $boot
$restoreBoot = $rb.Boot; $snapTime = $rb.Snap

$infoSql = @"
SELECT @@SERVERNAME AS server_name,
       CONVERT(nvarchar(50), SERVERPROPERTY('ProductVersion')) AS ver,
       CONVERT(nvarchar(100), SERVERPROPERTY('Edition')) AS edition,
       (SELECT sqlserver_start_time FROM sys.dm_os_sys_info) AS start_time,
       IS_SRVROLEMEMBER('sysadmin') AS is_sysadmin, SUSER_SNAME() AS login_name
"@
$sqlInfo = $null
try { $sqlInfo = @(Invoke-Q $infoSql)[0] } catch { Write-Warning "Khong vao duoc SQL bang tai khoan Windows: $($_.Exception.Message)" }
if (-not $SqlLogin -and ($null -eq $sqlInfo -or $sqlInfo.is_sysadmin -ne 1)) {
    if ($sqlInfo) { Write-Warning "Login $($sqlInfo.login_name) KHONG phai sysadmin - se thieu DB." }
    if ((Read-Host 'Dang nhap SQL bang user/pass? (Y/n)') -notmatch '^(n|k)') {
        Set-SqlLogin
        $sqlInfo = @(Invoke-Q $infoSql)[0]
    }
}
if ($null -eq $sqlInfo) { Stop-Transcript | Out-Null; throw 'Khong ket noi duoc SQL Server - kiem tra service MSSQL va tai khoan.' }
$sqlStart = [datetime]$sqlInfo.start_time
$limit = $(if ($restoreBoot -lt $sqlStart) { $restoreBoot } else { $sqlStart }).ToString('yyyy-MM-ddTHH:mm:ss')   # bỏ qua dữ liệu "tương lai"

if (-not $NoSafety) { try { [void](Invoke-Q 'EXEC msdb.dbo.sysmail_stop_sp;'); $safety += [pscustomobject]@{ Service = 'Database Mail'; Truoc = ''; Sau = 'Stopped' } } catch {} }

# ---------------- 3. Từng database ----------------
Write-Host '== [3] Kiem tra tung database' -ForegroundColor Cyan
$dbs = @(Invoke-Q @"
SELECT d.name, d.state_desc, d.recovery_model_desc,
       CAST(SUM(CAST(mf.size AS bigint))*8/1024.0 AS decimal(18,1)) AS size_mb,
       (SELECT MAX(backup_finish_date) FROM msdb.dbo.backupset b WHERE b.database_name=d.name AND b.type='D' AND b.is_snapshot=0) AS last_full,
       (SELECT MAX(backup_finish_date) FROM msdb.dbo.backupset b WHERE b.database_name=d.name AND b.type='I') AS last_diff,
       (SELECT MAX(backup_finish_date) FROM msdb.dbo.backupset b WHERE b.database_name=d.name AND b.type='L') AS last_log,
       (SELECT MAX(backup_finish_date) FROM msdb.dbo.backupset b WHERE b.database_name=d.name AND b.is_snapshot=1) AS last_vss
FROM sys.databases d JOIN sys.master_files mf ON mf.database_id = d.database_id
WHERE d.database_id > 4
GROUP BY d.name, d.state_desc, d.recovery_model_desc
ORDER BY d.name
"@)

$candSql = @"
SELECT s.name AS sch, t.name AS tbl, c.name AS col,
       ISNULL((SELECT SUM(p.rows) FROM sys.partitions p WHERE p.object_id=t.object_id AND p.index_id IN (0,1)),0) AS row_count,
       CASE WHEN EXISTS (SELECT 1 FROM sys.index_columns ic WHERE ic.object_id=t.object_id AND ic.column_id=c.column_id AND ic.key_ordinal=1) THEN 1 ELSE 0 END AS indexed,
       ty.name AS tname, c.scale AS tscale
FROM sys.tables t
JOIN sys.schemas s ON s.schema_id=t.schema_id
JOIN sys.columns c ON c.object_id=t.object_id
JOIN sys.types ty ON ty.user_type_id=c.user_type_id
WHERE t.is_ms_shipped=0 AND ty.name IN ('datetime','datetime2','smalldatetime','datetimeoffset','date')
"@

# Kiểm tra nhanh tình trạng file DB (thay cho CHECKDB đầy đủ)
$suspect = @{}; try { foreach ($sp in @(Invoke-Q "SELECT DB_NAME(database_id) AS db, COUNT(*) AS n FROM msdb.dbo.suspect_pages GROUP BY database_id")) { $suspect[[string]$sp.db] = [int]$sp.n } } catch {}
$badFiles = @{}; foreach ($bf in @(Invoke-Q "SELECT DB_NAME(database_id) AS db, name, state_desc FROM sys.master_files WHERE state_desc <> 'ONLINE' AND database_id > 4")) { $badFiles[[string]$bf.db] += "$($bf.name)=$($bf.state_desc) " }
$errLog = @(); try { $errLog = @(Invoke-Q "EXEC sys.xp_readerrorlog 0, 1, N'Error: 82'" | Where-Object { $_.Text -match 'Error: 82[345],' }) } catch {}
$dbResults = @(); $colResults = @()
foreach ($d in $dbs) {
    $name = [string]$d.name
    Write-Host "   - $name ($($d.state_desc))"
    $r = [ordered]@{
        Database = $name; State = [string]$d.state_desc; Recovery = [string]$d.recovery_model_desc; SizeMB = $d.size_mb
        Tables = 0; Rows = 0; Latest = $null; LatestSource = ''
        LastFull = Get-Val $d.last_full; LastDiff = Get-Val $d.last_diff; LastLog = Get-Val $d.last_log; LastVss = Get-Val $d.last_vss
        CheckDb = 'Không chạy'; QuickCheck = ''; LastGoodCheckDb = ''; Note = ''
    }
    if ($r.State -eq 'ONLINE') {
        try {
            $st = @(Invoke-Q "SELECT COUNT(DISTINCT t.object_id) AS n, ISNULL(SUM(p.rows),0) AS r FROM sys.tables t JOIN sys.partitions p ON p.object_id=t.object_id AND p.index_id IN (0,1) WHERE t.is_ms_shipped=0" $name)[0]
            $r.Tables = $st.n; $r.Rows = $st.r
            $pick = @(Invoke-Q $candSql $name) |
                Where-Object { [int64]$_.row_count -gt 0 -and ($_.indexed -eq 1 -or [int64]$_.row_count -le $MaxScanRows) } |
                Sort-Object @{ e = { $_.indexed }; Descending = $true }, @{ e = { [int64]$_.row_count }; Descending = $true } |
                Select-Object -First $MaxColumnsPerDb
            $found = @()
            foreach ($p in $pick) {
                $obj = (Q $p.sch) + '.' + (Q $p.tbl); $col = Q $p.col
                $T = if ($p.tname -in 'datetime2', 'datetimeoffset') { "$($p.tname)($($p.tscale))" } else { [string]$p.tname }
                $disp = if ($T -like 'datetimeoffset*') { "CONVERT(datetime2(0), SWITCHOFFSET(MAX($col), DATEPART(TZOFFSET, SYSDATETIMEOFFSET())))" } else { "CONVERT(datetime2(0), MAX($col))" }
                try {
                    $mx = Get-Val (@(Invoke-Q "SELECT $disp AS mx FROM $obj WITH (NOLOCK) WHERE $col <= $(Get-LocalExpr $T ([datetime]$limit))" $name 60)[0].mx)
                    if ($mx) { $found += [pscustomobject]@{ Database = $name; Table = "$($p.sch).$($p.tbl)"; Column = [string]$p.col; Rows = [int64]$p.row_count; Latest = [datetime]$mx; Sch = [string]$p.sch; Tbl = [string]$p.tbl; Indexed = [int]$p.indexed; Type = $T } }
                } catch { }
            }
            $top = @($found | Sort-Object Latest -Descending | Select-Object -First $TopColumns)
            $colResults += $top
            if ($top.Count) { $r.Latest = $top[0].Latest; $r.LatestSource = "$($top[0].Table).$($top[0].Column)" } else { $r.Note = 'Không tìm thấy cột ngày giờ có dữ liệu' }
        } catch { $r.Note = 'Lỗi đọc: ' + $_.Exception.Message }
        $issues = @(); $notes = @()
        if ($badFiles.ContainsKey($name)) { $issues += "File không ONLINE: $($badFiles[$name])" }
        if ($suspect.ContainsKey($name)) { $issues += "suspect_pages có $($suspect[$name]) trang lỗi" }
        if ($r.Note -like 'Lỗi đọc*') { $issues += $r.Note }
        try { [void](Invoke-Q "DBCC CHECKALLOC($(Q $name)) WITH NO_INFOMSGS" 'master' 600) }
        catch { if ($_.Exception.Message -match 'timeout|Timeout') { $notes += 'CHECKALLOC quá 10 phút, bỏ qua' } else { $issues += 'CHECKALLOC: ' + $_.Exception.Message } }
        $r.QuickCheck = if ($issues.Count) { 'LỖI: ' + ($issues -join '; ') } else { 'OK' + $(if ($notes.Count) { ' (' + ($notes -join '; ') + ')' }) }
        try {
            $lk = @(Invoke-Q "DBCC DBINFO($(Q $name)) WITH TABLERESULTS, NO_INFOMSGS") | Where-Object { $_.Field -eq 'dbi_dbccLastKnownGood' } | Select-Object -First 1
            if ($lk) { $v = [string]$lk.VALUE; $r.LastGoodCheckDb = if ($v -like '1900-01-01*') { 'Chưa từng chạy' } else { $v } }
        } catch {}
        if ($CheckDb) {
            Write-Host "     CHECKDB..."
            try { [void](Invoke-Q "DBCC CHECKDB($(Q $name)) WITH PHYSICAL_ONLY, NO_INFOMSGS" 'master' 0); $r.CheckDb = 'OK' }
            catch { $r.CheckDb = 'LỖI: ' + $_.Exception.Message }
        }
    } else { $r.Note = 'Database không ONLINE'; $r.QuickCheck = 'LỖI: database ' + $r.State }
    $dbResults += [pscustomobject]$r
}

# ---------------- 3b. Bảng "nóng" + vân tay dữ liệu để đối chiếu với server chính ----------------
# Mốc cắt = GIỜ BACKUP (khai báo, hoặc thời điểm chụp từ event log). Mọi so sánh làm bằng KIỂU GỐC của cột
# (datetimeoffset có múi giờ được xử lý đúng). Khoảng đếm: từ (bản ghi mới nhất trên restore - $CompareDays ngày)
# tới (giờ backup - 10 phút) -> nếu server chính có thêm dòng trong khoảng này nghĩa là bản restore THIẾU dữ liệu.
Write-Host '== [3b] Lay van tay du lieu de doi chieu server chinh' -ForegroundColor Cyan
$cutPoint = if ($null -ne $ExpectedBackupTime) { [datetime]$ExpectedBackupTime } elseif ($snapTime) { [datetime]$snapTime } else { $null }
$cutLabel = if ($null -ne $ExpectedBackupTime) { 'giờ backup khai báo' } elseif ($snapTime) { 'thời điểm chụp (event log)' } else { 'bản ghi mới nhất của từng bảng' }
$hot = @($colResults | Where-Object { $_.Indexed -eq 1 -and $_.Type -ne 'date' } | Group-Object Database | ForEach-Object {
        @($_.Group | Group-Object Table | ForEach-Object { $_.Group | Sort-Object Latest -Descending | Select-Object -First 1 }) |
            Sort-Object Latest -Descending | Select-Object -First 2
    } | Sort-Object Latest -Descending | Select-Object -First $CompareTables)
$fp = @(); $samples = @(); $i = 0; $sampledDb = @{}
foreach ($h in $hot) {
    $obj = (Q $h.Sch) + '.' + (Q $h.Tbl); $col = Q $h.Column; $T = $h.Type
    $cutExpr = if ($cutPoint) { Get-LocalExpr $T $cutPoint } else { "(SELECT MAX($col) FROM $obj WITH (NOLOCK) WHERE $col <= $(Get-LocalExpr $T ([datetime]$limit))))" }
    $batch = @"
DECLARE @cut $T = $cutExpr;
DECLARE @mx $T = (SELECT MAX($col) FROM $obj WITH (NOLOCK) WHERE $col <= @cut);
DECLARE @tu $T = DATEADD(day, -$CompareDays, @mx), @den $T = DATEADD(minute, -10, @cut);
SELECT CONVERT(nvarchar(50), @tu, 127) AS tu_s, CONVERT(nvarchar(50), @den, 127) AS den_s,
       COUNT_BIG(*) AS c, CONVERT(nvarchar(50), MAX($col), 127) AS mx_s, 0 AS chk
FROM $obj WITH (NOLOCK) WHERE $col > @tu AND $col < @den;
"@
    Write-Host "   - $($h.Database) / $($h.Table).$($h.Column)"
    try {
        $x = @(Invoke-Q $batch $h.Database 90)[0]
        if (-not (Get-Val $x.tu_s)) { continue }
        $i++
        $fp += [pscustomobject]@{ Id = $i; Database = $h.Database; Table = $h.Table; Column = $h.Column; Sch = $h.Sch; Tbl = $h.Tbl; Type = $T
            Tu = [string]$x.tu_s; Den = [string]$x.den_s; Rows = [int64]$x.c; Max = [string](Get-Val $x.mx_s); Chk = if (Get-Val $x.chk) { [int]$x.chk } else { 0 }
            Query = "SELECT COUNT_BIG(*), MAX($col) FROM $(Q $h.Database).$obj WITH (NOLOCK) WHERE $col > CONVERT($T, N'$($x.tu_s)', 127) AND $col < CONVERT($T, N'$($x.den_s)', 127)" }
    } catch { Write-Warning "Bo qua $($h.Database).$($h.Table): $($_.Exception.Message)"; continue }
    # Mẫu 5 bản ghi mới nhất trước giờ backup (chỉ khoá chính + cột ngày, không lấy dữ liệu khách hàng) - mỗi bảng đối chiếu
    if ($true) {
        try {
            $pk = @(Invoke-Q "SELECT c.name FROM sys.indexes i JOIN sys.index_columns ic ON ic.object_id=i.object_id AND ic.index_id=i.index_id JOIN sys.columns c ON c.object_id=ic.object_id AND c.column_id=ic.column_id WHERE i.is_primary_key=1 AND i.object_id=OBJECT_ID(N'$($obj.Replace("'","''"))') ORDER BY ic.key_ordinal" $h.Database | ForEach-Object { [string]$_.name } | Where-Object { $_ -ne $h.Column } | Select-Object -First 3)
            $sel = (@($pk | ForEach-Object { "CONVERT(nvarchar(100), $(Q $_)) AS $(Q $_)" }) + "CONVERT(nvarchar(50), $col, 127) AS $col") -join ', '
            $sq = "SELECT TOP (5) $sel FROM $(Q $h.Database).$obj WITH (NOLOCK) WHERE $col < CONVERT($T, N'$($fp[-1].Den)', 127) ORDER BY $col DESC"
            $rows = @(Invoke-Q $sq $h.Database 60)
            $cols = @($pk) + $h.Column
            $samples += [pscustomobject]@{ FpId = $fp[-1].Id; Database = $h.Database; Table = $h.Table; Columns = $cols; PkCols = @($pk); Query = $sq
                Rows = @($rows | ForEach-Object { $row = $_; ,@($cols | ForEach-Object { [string](Get-Val $row[$_]) }) }) }
            $sampledDb[$h.Database] = $true
        } catch { Write-Warning "Khong lay duoc mau $($h.Database).$($h.Table): $($_.Exception.Message)" }
    }
}

# File SQL đối chiếu: chạy trên SERVER CHÍNH, kết quả tự so sánh và ghi KHỚP / LỆCH
function S([string]$v) { "N'" + $v.Replace("'", "''") + "'" }
$sqlOut = New-Object System.Text.StringBuilder
[void]$sqlOut.AppendLine(@"
/* =====================================================================
   ĐỐI CHIẾU BẢN RESTORE VỚI SERVER CHÍNH  -  CHỈ ĐỌC (SELECT ... WITH NOLOCK)
   Tạo tự động bởi Verify-Restore.ps1 trên $env:COMPUTERNAME lúc $(Format-Dt $checkedAt)
   Mốc cắt: $(Format-Dt $cutPoint) ($cutLabel), trừ 10 phút.
   CÁCH DÙNG: mở SSMS kết nối SERVER CHÍNH (KHÔNG phải bản restore), mở file này, bấm F5,
   chụp màn hình kết quả (thấy tên server ở thanh trạng thái) đưa vào báo cáo.
   Số liệu cột RESTORE được ghi sẵn bên dưới; SQL đếm lại CÙNG khoảng thời gian trên server chính.
   KẾT QUẢ 1 = KẾT LUẬN: "ĐƯỢC DUYỆT" khi MỌI bản ghi mẫu lấy từ bản restore (5 bản ghi mới nhất trước giờ backup
               của mỗi bảng) đều TỒN TẠI trên server chính với đúng khoá chính và đúng thời gian.
   KẾT QUẢ 2 = chi tiết từng bản ghi.  KẾT QUẢ 3 = đếm số dòng cùng khoảng thời gian (tham khảo).
   ===================================================================== */
SET NOCOUNT ON;
DECLARE @r TABLE (id int PRIMARY KEY, db sysname, tbl nvarchar(300), col sysname, kieu sysname, tu nvarchar(50), den nvarchar(50),
    restore_rows bigint, restore_max nvarchar(50), restore_chk int,
    prod_rows bigint NULL, prod_max nvarchar(50) NULL, prod_chk int NULL, prod_now nvarchar(50) NULL, loi nvarchar(2000) NULL);
DECLARE @tus nvarchar(50), @dens nvarchar(50), @c bigint, @mx nvarchar(50), @chk int, @now nvarchar(50);
"@)
if ($fp.Count) {
    [void]$sqlOut.AppendLine('INSERT @r (id, db, tbl, col, kieu, tu, den, restore_rows, restore_max, restore_chk) VALUES')
    [void]$sqlOut.AppendLine((($fp | ForEach-Object {
        " ($($_.Id), $(S $_.Database), $(S $_.Table), $(S $_.Column), $(S $_.Type), $(S $_.Tu), $(S $_.Den), $($_.Rows), $(if ($_.Max) { S $_.Max } else { 'NULL' }), $($_.Chk))"
    }) -join ",`n") + ';')
    foreach ($f in $fp) {
        $o = (Q $f.Database) + '.' + (Q $f.Sch) + '.' + (Q $f.Tbl); $cc = Q $f.Column; $T = $f.Type
        $inner = "DECLARE @tu $T = CONVERT($T, @tus, 127), @den $T = CONVERT($T, @dens, 127); SELECT @c=COUNT_BIG(*), @mx=CONVERT(nvarchar(50), MAX($cc), 127), @chk=0 FROM $o WITH (NOLOCK) WHERE $cc > @tu AND $cc < @den; SELECT @now=CONVERT(nvarchar(50), MAX($cc), 127) FROM $o WITH (NOLOCK);"
        [void]$sqlOut.AppendLine(@"
-- [$($f.Id)] $($f.Database) / $($f.Table).$($f.Column)  ($T)
SELECT @tus=tu, @dens=den, @c=NULL, @mx=NULL, @chk=NULL, @now=NULL FROM @r WHERE id=$($f.Id);
BEGIN TRY
    EXEC sp_executesql N'$($inner.Replace("'","''"))',
        N'@tus nvarchar(50), @dens nvarchar(50), @c bigint OUTPUT, @mx nvarchar(50) OUTPUT, @chk int OUTPUT, @now nvarchar(50) OUTPUT',
        @tus=@tus, @dens=@dens, @c=@c OUTPUT, @mx=@mx OUTPUT, @chk=@chk OUTPUT, @now=@now OUTPUT;
    UPDATE @r SET prod_rows=@c, prod_max=@mx, prod_chk=ISNULL(@chk,0), prod_now=@now WHERE id=$($f.Id);
END TRY BEGIN CATCH UPDATE @r SET loi=ERROR_MESSAGE() WHERE id=$($f.Id); END CATCH;
"@)
    }
    # Kiểm tra từng bản ghi mẫu có tồn tại trên server chính với ĐÚNG khoá + ĐÚNG thời gian
    [void]$sqlOut.AppendLine(@"
IF OBJECT_ID('tempdb..#m') IS NOT NULL DROP TABLE #m;
CREATE TABLE #m (fid int, stt int, k1 nvarchar(100) NULL, k2 nvarchar(100) NULL, k3 nvarchar(100) NULL, ts nvarchar(50), found bit NOT NULL DEFAULT 0, loi nvarchar(2000) NULL);
"@)
    $mRows = @()
    foreach ($s in $samples) { $stt = 0; foreach ($row in $s.Rows) { $stt++; $k = @($row | Select-Object -First $s.PkCols.Count); $ts = $row[-1]
        $kv = @(0..2 | ForEach-Object { if ($_ -lt $k.Count -and $k[$_] -ne '') { S $k[$_] } else { 'NULL' } })
        $mRows += " ($($s.FpId), $stt, $($kv -join ', '), $(S $ts))" } }
    if ($mRows.Count) { [void]$sqlOut.AppendLine("INSERT #m (fid, stt, k1, k2, k3, ts) VALUES`n" + ($mRows -join ",`n") + ';') }
    foreach ($s in $samples) {
        $f = $fp | Where-Object Id -eq $s.FpId; $o = (Q $f.Database) + '.' + (Q $f.Sch) + '.' + (Q $f.Tbl)
        $cond = @("x.$(Q $f.Column) = CONVERT($($f.Type), m.ts, 127)")
        for ($j = 0; $j -lt $s.PkCols.Count; $j++) { $cond += "CONVERT(nvarchar(100), x.$(Q $s.PkCols[$j])) = m.k$($j+1)" }
        $upd = "UPDATE m SET found = 1 FROM #m m WHERE m.fid = $($s.FpId) AND EXISTS (SELECT 1 FROM $o x WITH (NOLOCK) WHERE $($cond -join ' AND '))"
        [void]$sqlOut.AppendLine("-- Bản ghi mẫu bảng [$($s.FpId)] $($s.Database) / $($s.Table)")
        [void]$sqlOut.AppendLine("BEGIN TRY EXEC sp_executesql N'$($upd.Replace("'","''"))'; END TRY BEGIN CATCH UPDATE #m SET loi = ERROR_MESSAGE() WHERE fid = $($s.FpId); END CATCH;")
    }
    [void]$sqlOut.AppendLine(@"
-- ===== KẾT QUẢ 1: KẾT LUẬN (chụp bảng này) =====
SELECT CASE WHEN NOT EXISTS (SELECT 1 FROM #m) THEN N'KHÔNG CÓ BẢN GHI MẪU'
            WHEN EXISTS (SELECT 1 FROM #m WHERE found = 0) THEN N'KHÔNG ĐẠT - có bản ghi không tìm thấy'
            ELSE N'ĐƯỢC DUYỆT' END AS [KẾT LUẬN],
       (SELECT COUNT(*) FROM #m WHERE found = 1) AS [Bản ghi tìm thấy], (SELECT COUNT(*) FROM #m) AS [Tổng bản ghi mẫu],
       (SELECT COUNT(*) FROM @r WHERE loi IS NULL AND restore_rows = prod_rows) AS [Bảng khớp số dòng (tham khảo)], (SELECT COUNT(*) FROM @r) AS [Tổng bảng],
       @@SERVERNAME AS [Chạy trên], SYSDATETIME() AS [Lúc chạy];
-- ===== KẾT QUẢ 2: từng bản ghi mẫu từ bản restore =====
SELECT m.fid AS [# Bảng], r.db AS [Database], r.tbl AS [Bảng], m.stt AS [STT],
       ISNULL(m.k1, N'') + ISNULL(N' | ' + m.k2, N'') + ISNULL(N' | ' + m.k3, N'') AS [Khoá chính], m.ts AS [Thời gian (trên restore)],
       CASE WHEN m.loi IS NOT NULL THEN N'LỖI: ' + m.loi WHEN m.found = 1 THEN N'CÓ - đúng giờ' ELSE N'KHÔNG TÌM THẤY' END AS [Trên server chính]
FROM #m m JOIN @r r ON r.id = m.fid ORDER BY m.fid, m.stt;
-- ===== KẾT QUẢ 3: đếm số dòng cùng khoảng thời gian (tham khảo) =====
"@)
    [void]$sqlOut.AppendLine(@"
SELECT id AS [#], db AS [Database], tbl AS [Bảng], col AS [Cột ngày], tu AS [Từ], den AS [Đến (giờ backup - 10 phút)],
       restore_rows AS [Số dòng RESTORE], prod_rows AS [Số dòng SERVER CHÍNH], prod_rows - restore_rows AS [Chênh lệch],
       restore_max AS [Mới nhất RESTORE], prod_max AS [Mới nhất SERVER CHÍNH (trong khoảng)],
       CASE WHEN loi IS NOT NULL THEN N'LỖI: ' + loi
            WHEN restore_rows = prod_rows AND ISNULL(restore_max,'') = ISNULL(prod_max,'') THEN N'KHỚP' ELSE N'LỆCH' END AS [Kết quả],
       prod_now AS [(Tham khảo) Dữ liệu hiện tại trên server chính], @@SERVERNAME AS [Chạy trên], SYSDATETIME() AS [Lúc chạy]
FROM @r ORDER BY id;
DROP TABLE #m;
"@)
} else { [void]$sqlOut.AppendLine("SELECT N'Bản restore không có bảng phù hợp để đối chiếu' AS thong_bao;") }
($sqlOut.ToString() -replace "`r?`n", "`r`n") | Out-File (Join-Path $outDir 'doi-chieu-server-chinh.sql') -Encoding utf8
$fp | Select-Object Id, Database, Table, Column, Type, Tu, Den, Rows, Max, Chk, Query | Export-Csv (Join-Path $outDir 'fingerprint.csv') -NoTypeInformation -Encoding UTF8

# ---------------- 4. Kết luận ----------------
$overall = $dbResults | Where-Object { $_.Latest } | Sort-Object Latest -Descending | Select-Object -First 1
$reasons = @()
$bad = @($dbResults | Where-Object { $_.State -ne 'ONLINE' })
if ($bad.Count) { $reasons += "DB không ONLINE: " + (($bad | ForEach-Object Database) -join ', ') }
if ($CheckDb) { $cf = @($dbResults | Where-Object { $_.State -eq 'ONLINE' -and $_.CheckDb -ne 'OK' }); if ($cf.Count) { $reasons += "CHECKDB lỗi: " + (($cf | ForEach-Object Database) -join ', ') } }
$qf = @($dbResults | Where-Object { $_.QuickCheck -like 'LỖI*' }); if ($qf.Count) { $reasons += "File DB có lỗi: " + (($qf | ForEach-Object Database) -join ', ') }
if ($errLog.Count) { $reasons += "SQL errorlog có $($errLog.Count) lỗi đọc file (823/824/825)" }
if (-not $overall) { $reasons += 'Không tìm thấy dữ liệu có ngày giờ' }
if ($reasons.Count) { $verdict = 'KHÔNG ĐẠT' }
elseif ($null -ne $ExpectedBackupTime) {
    $minOk = $ExpectedBackupTime.AddHours(-$ToleranceHours)
    if ($overall.Latest -ge $minOk) { $verdict = 'ĐẠT' }
    else { $verdict = 'KHÔNG ĐẠT'; $reasons += "Dữ liệu mới nhất ($(Format-Dt $overall.Latest)) cũ hơn mốc cho phép ($(Format-Dt $minOk))" }
} else { $verdict = 'CẦN ĐỐI CHIẾU'; $reasons += 'Chưa nhập giờ backup, cần đối chiếu tay với giờ của bản backup' }
if ($null -ne $ExpectedBackupTime -and $snapTime -and $snapTime -gt $ExpectedBackupTime.AddHours(2)) {
    if ($verdict -eq 'ĐẠT') { $verdict = 'CẦN ĐỐI CHIẾU' }
    $reasons += "Thời điểm chụp ($(Format-Dt $snapTime)) mới hơn giờ backup khai báo ($(Format-Dt $ExpectedBackupTime)) - kiểm tra lại giờ của bản backup"
}
if ($null -ne $ExpectedBackupTime -and $overall -and $overall.Latest -gt $ExpectedBackupTime.AddHours(2)) { $reasons += "Ghi chú: có dữ liệu ($(Format-Dt $overall.Latest)) mới hơn giờ backup khai báo - giờ khai báo có thể chưa đúng, hoặc đó là cột ngày tương lai" }
$color = @{ 'ĐẠT' = '#1a7f37'; 'KHÔNG ĐẠT' = '#cf222e'; 'CẦN ĐỐI CHIẾU' = '#9a6700' }[$verdict]

# ---------------- 5. Xuất báo cáo ----------------
$summary = [pscustomobject]@{
    Server = $env:COMPUTERNAME; SqlServerName = [string]$sqlInfo.server_name; IP = $ips
    CheckedAt = Format-Dt $checkedAt; RestoreBoot = Format-Dt $restoreBoot; SnapshotPoint = Format-Dt $snapTime
    ExpectedBackup = Format-Dt $ExpectedBackupTime; LatestData = Format-Dt $overall.Latest; LatestSource = if ($overall) { "$($overall.Database): $($overall.LatestSource)" } else { '' }
    Databases = $dbResults.Count; Verdict = $verdict; Reasons = $reasons -join ' | '; CheckedBy = "$env:USERDOMAIN\$env:USERNAME"
}
$summary    | Export-Csv (Join-Path $outDir 'summary.csv') -NoTypeInformation -Encoding UTF8
$dbResults  | Export-Csv (Join-Path $outDir 'databases.csv') -NoTypeInformation -Encoding UTF8
$colResults | Export-Csv (Join-Path $outDir 'latest-data.csv') -NoTypeInformation -Encoding UTF8

$dbRowsHtml = ($dbResults | ForEach-Object {
    "<tr><td>$(Enc $_.Database)</td><td>$(Enc $_.State)</td><td class=n>$(Enc $_.SizeMB)</td><td class=n>$(Enc $_.Tables)</td><td class=n>$('{0:N0}' -f [int64]$_.Rows)</td><td><b>$(Enc $_.Latest)</b><br><small>$(Enc $_.LatestSource)</small></td><td>$(Enc $_.LastFull)</td><td>$(Enc $_.LastDiff)</td><td>$(Enc $_.LastLog)</td><td>$(Enc $_.LastVss)</td><td>$(Enc $_.QuickCheck)$(if ($_.CheckDb -ne 'Không chạy') { '<br>CHECKDB: ' + (Enc $_.CheckDb) })</td><td>$(Enc $_.LastGoodCheckDb)</td><td>$(Enc $_.Note)</td></tr>"
}) -join "`n"
$colRowsHtml = ($colResults | ForEach-Object {
    "<tr><td>$(Enc $_.Database)</td><td>$(Enc $_.Table)</td><td>$(Enc $_.Column)</td><td class=n>$('{0:N0}' -f $_.Rows)</td><td><b>$(Enc $_.Latest)</b></td></tr>"
}) -join "`n"
$fpHtml = if ($fp.Count) { ($fp | ForEach-Object {
    "<tr><td>$($_.Id)</td><td>$(Enc $_.Database)</td><td>$(Enc $_.Table)</td><td>$(Enc $_.Column)</td><td>$(Enc $_.Tu)<br>→ $(Enc $_.Den)</td><td class=n><b>$('{0:N0}' -f $_.Rows)</b></td><td><b>$(Enc $_.Max)</b></td><td class=blank></td><td class=blank></td></tr>"
}) -join "`n" } else { '<tr><td colspan=10>Không tìm thấy bảng có cột ngày được đánh index để đối chiếu</td></tr>' }
$sampleHtml = if ($samples.Count) { ($samples | ForEach-Object {
    $s = $_
    $head = ($s.Columns | ForEach-Object { "<th>$(Enc $_)</th>" }) -join ''
    $body = ($s.Rows | ForEach-Object { '<tr>' + (($_ | ForEach-Object { "<td>$(Enc $_)</td>" }) -join '') + '</tr>' }) -join ''
    "<p><b>$(Enc $s.Database) / $(Enc $s.Table)</b></p><table><tr>$head</tr>$body</table><p class=q>$(Enc $s.Query)</p>"
}) -join "`n" } else { '<p>Không có mẫu.</p>' }
$safeHtml = if ($safety.Count) { ($safety | ForEach-Object { "<tr><td>$(Enc $_.Service)</td><td>$(Enc $_.Truoc)</td><td>$(Enc $_.Sau)</td></tr>" }) -join "`n" } else { '<tr><td colspan=3>Không thực hiện (-NoSafety) hoặc không có service nào</td></tr>' }

$html = @"
<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8"><title>Biên bản kiểm tra restore - $(Enc $env:COMPUTERNAME)</title>
<style>
body{font-family:Segoe UI,Arial,sans-serif;font-size:13px;margin:24px;color:#1f2328}
h1{font-size:20px;margin:0 0 4px} h2{font-size:15px;margin:22px 0 6px;border-bottom:2px solid #d0d7de;padding-bottom:3px}
table{border-collapse:collapse;width:100%} th,td{border:1px solid #d0d7de;padding:4px 6px;vertical-align:top;text-align:left}
th{background:#f6f8fa} td.n{text-align:right} .kv td:first-child{width:260px;background:#f6f8fa;font-weight:600}
.verdict{display:inline-block;padding:6px 16px;color:#fff;font-size:18px;font-weight:700;border-radius:4px;background:$color}
.sign{margin-top:40px;display:flex;justify-content:space-around;text-align:center} .sign div{width:40%}
td.blank{min-width:90px} p.q{font-family:Consolas,monospace;font-size:11px;color:#57606a;word-break:break-all}
@media print{body{margin:10mm} h2{page-break-after:avoid} tr{page-break-inside:avoid}}
</style></head><body>
<h1>BIÊN BẢN KIỂM TRA KHÔI PHỤC BACKUP SERVER</h1>
<div>Ngày kiểm tra: <b>$(Enc $checkedAt)</b> &nbsp;|&nbsp; Người kiểm tra: <b>$(Enc $summary.CheckedBy)</b></div>
<p><span class="verdict">KẾT LUẬN SƠ BỘ (trên bản restore): $verdict</span></p>
<p><b>Kết luận cuối cùng = kết quả chạy file đối chiếu trên SERVER CHÍNH (mục 4 + phụ lục ảnh).</b></p>
<p>$((($reasons | ForEach-Object { Enc $_ }) -join '<br>'))</p>

<h2>1. Thông tin server restore</h2>
<table class="kv">
<tr><td>Tên máy (Windows)</td><td>$(Enc $env:COMPUTERNAME)</td></tr>
<tr><td>Tên SQL (@@SERVERNAME)</td><td>$(Enc $sqlInfo.server_name)</td></tr>
<tr><td>IP</td><td>$(Enc $ips)</td></tr>
<tr><td>Hệ điều hành</td><td>$(Enc $os.Caption)</td></tr>
<tr><td>SQL Server</td><td>$(Enc $sqlInfo.ver) - $(Enc $sqlInfo.edition)</td></tr>
<tr><td>Khởi động lần đầu sau restore</td><td>$(Enc $restoreBoot) <small>($(Enc $rb.How); sau đó khởi động lại $($rb.LaterBoots) lần, lần gần nhất $(Enc $boot))</small></td></tr>
<tr><td>Thời điểm chụp backup (sự kiện Windows cuối cùng trước restore)</td><td><b>$(Enc $snapTime)</b></td></tr>
<tr><td>Giờ của bản backup (khai báo)</td><td>$(Enc $ExpectedBackupTime)</td></tr>
<tr><td>Dữ liệu mới nhất tìm thấy</td><td><b>$(Enc $overall.Latest)</b> &nbsp; ($(Enc $summary.LatestSource))</td></tr>
<tr><td>SQL errorlog từ lúc khởi động (lỗi đọc file 823/824/825)</td><td>$(if ($errLog.Count) { "<b style='color:#cf222e'>$($errLog.Count) lỗi</b>" } else { 'Không có lỗi' })</td></tr>
<tr><td>Login SQL dùng để kiểm tra</td><td>$(Enc $sqlInfo.login_name) (sysadmin: $(Enc $sqlInfo.is_sysadmin))</td></tr>
</table>

<h2>2. Danh sách database</h2>
<table><tr><th>Database</th><th>Trạng thái</th><th>Dung lượng MB</th><th>Số bảng</th><th>Số dòng</th><th>Dữ liệu mới nhất</th><th>Full backup cuối (SQL)</th><th>Diff cuối</th><th>Log cuối</th><th>Snapshot/VSS cuối (Veeam)</th><th>Kiểm tra file DB</th><th>CHECKDB tốt gần nhất (server gốc)</th><th>Ghi chú</th></tr>
$dbRowsHtml
</table>

<h2>3. Bằng chứng dữ liệu mới nhất (top $TopColumns cột ngày giờ mỗi database)</h2>
<table><tr><th>Database</th><th>Bảng</th><th>Cột</th><th>Số dòng</th><th>Giá trị mới nhất</th></tr>
$colRowsHtml
</table>

<h2>4. Đối chiếu với server chính (bằng chứng độc lập)</h2>
<p>Script tự chọn các bảng có dữ liệu mới nhất sát giờ backup. Mốc cắt: <b>$(Enc $cutPoint)</b> ($cutLabel) trừ 10 phút. Khoảng đếm: từ $CompareDays ngày trước bản ghi mới nhất trên restore tới mốc cắt.
Chạy file <b>doi-chieu-server-chinh.sql</b> (trong thư mục báo cáo) trên <b>SERVER CHÍNH</b> bằng SSMS: SQL sẽ đếm lại cùng điều kiện và ghi
<b>KHỚP / LỆCH</b>. Số dòng và bản ghi mới nhất trùng khớp chứng minh bản restore chứa đúng dữ liệu của server chính tại thời điểm backup.
Đính kèm ảnh chụp kết quả vào báo cáo.</p>
<table><tr><th>#</th><th>Database</th><th>Bảng</th><th>Cột ngày</th><th>Khoảng thời gian</th><th>Số dòng RESTORE</th><th>Mới nhất RESTORE</th><th>Số dòng SERVER CHÍNH</th><th>Khớp?</th></tr>
$fpHtml
</table>

<h2>5. Bản ghi mẫu trên bản restore (5 bản ghi mới nhất trước giờ backup mỗi bảng, chỉ khoá chính + thời gian)</h2>
<p>File đối chiếu kiểm tra từng bản ghi này có tồn tại trên server chính với đúng khoá và đúng thời gian. Tất cả tồn tại = <b>ĐƯỢC DUYỆT</b>.</p>
$sampleHtml

<h2>6. Biện pháp an toàn đã áp dụng trên server restore</h2>
<table><tr><th>Service</th><th>Trước</th><th>Sau</th></tr>
$safeHtml
</table>
<p><small>Bỏ qua dữ liệu có ngày lớn hơn lúc bản restore khởi động lần đầu / SQL khởi động ($limit) để tránh cột ngày "tương lai" (hạn dùng, lịch hẹn...).
Script chỉ đọc dữ liệu (SELECT ... WITH NOLOCK), không sửa database.</small></p>

<div class="sign"><div>Người kiểm tra<br><br><br><br>.............................</div><div>Người phê duyệt<br><br><br><br>.............................</div></div>
</body></html>
"@
$reportPath = Join-Path $outDir 'report.html'
$html | Out-File $reportPath -Encoding utf8
Stop-Transcript | Out-Null

Write-Host ''
Write-Host "KET LUAN SO BO (tren ban restore): $verdict - CHUA doi chieu server chinh   | Du lieu moi nhat: $(Format-Dt $overall.Latest)   | Snapshot: $(Format-Dt $snapTime)" -ForegroundColor Yellow
Write-Host "Bao cao: $reportPath" -ForegroundColor Green
Write-Host "Buoc tiep: mo file doi-chieu-server-chinh.sql trong SSMS ket noi SERVER CHINH, F5, chup man hinh ket qua." -ForegroundColor Green
Start-Process $reportPath
