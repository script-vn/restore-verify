# Bootstrap - chay tren server restore (PowerShell Run as administrator):
#   irm https://raw.githubusercontent.com/script-vn/restore-verify/main/run.ps1 | iex
# Tu nhan dien may (SQL / IIS / ung dung) roi hien menu chon kieu kiem tra.
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
& {
$base = 'https://raw.githubusercontent.com/script-vn/restore-verify/main/'
function Get-Remote([string]$f) { [scriptblock]::Create((Invoke-RestMethod -Uri ($base + $f) -UseBasicParsing).TrimStart([char]0xFEFF)) }
if (-not ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole('Administrators')) {
    Write-Host 'Can mo PowerShell bang "Run as administrator" roi chay lai.' -ForegroundColor Red; return
}
$safeNames = 'SQLSERVERAGENT', 'SQLAgent$*', 'Veeam*', 'cloudbase-init', 'windows_exporter', 'Zabbix*'

# ---- Nhan dien ----
$sql = @(Get-Service -Name 'MSSQLSERVER', 'MSSQL$*' -ErrorAction SilentlyContinue)
$iis = Get-Service -Name W3SVC -ErrorAction SilentlyContinue
$infraRx = 'veeam|zabbix|teamviewer|ultraviewer|virtio|qemu|spice agent|\\microsoft|\\windows (media player|mail|photo viewer|nt|defender|portable devices|sidebar)\\|\\common files\\|\\internet explorer\\|\\windowsapps\\|\\dotnet\\|windows defender|cloudbase|windows_exporter|vmware|google|mozilla'
$apps = @(Get-CimInstance Win32_Service | ForEach-Object {
    if ($_.PathName -match '^\s*"?([a-zA-Z]:\\[^"]*?\.exe)') { $exe = $Matches[1] } else { $exe = $null }
    if ($exe -and $exe -notmatch '^[a-z]:\\(windows|programdata)\\' -and $exe -notmatch $infraRx) { $exe }
})
$appDirs = @($apps | ForEach-Object { $p = $_ -split '\\'; if ($_ -match '^[a-z]:\\program files( \(x86\))?\\' -and $p.Count -ge 4) { $p[0..2] -join '\' } elseif ($p.Count -ge 3) { $p[0..1] -join '\' } } | Select-Object -Unique)
$risky = @(Get-Service -Name $safeNames -ErrorAction SilentlyContinue | Where-Object { $_.Status -eq 'Running' -or $_.StartType -ne 'Disabled' })

Write-Host ''
Write-Host "=== KIEM TRA BAN RESTORE - may: $env:COMPUTERNAME ===" -ForegroundColor Cyan
Write-Host ("  SQL Server : " + $(if ($sql.Count) { 'CO  (' + (($sql | ForEach-Object { "$($_.Name) $($_.Status)" }) -join ', ') + ')' } else { 'KHONG' }))
Write-Host ("  IIS (web)  : " + $(if ($iis) { "CO  ($($iis.Status))" } else { 'KHONG' }))
Write-Host ("  Ung dung   : " + $(if ($appDirs.Count) { ($appDirs -join ', ') + "  ($($apps.Count) service)" } else { 'khong thay service ung dung' }))
Write-Host ("  Service nguy hiem chua tat: " + $(if ($risky.Count) { ($risky | ForEach-Object Name) -join ', ' } else { 'khong' })) -ForegroundColor $(if ($risky.Count) { 'Yellow' } else { 'Gray' })
$def = if ($sql.Count -and ($appDirs.Count -or $iis)) { '3' } elseif ($sql.Count) { '1' } else { '2' }
$menu = [ordered]@{
    '1' = 'Kiem tra DATABASE (SQL): du lieu moi nhat + doi-chieu-server-chinh.sql'
    '2' = 'Kiem tra FILE ung dung: file moi nhat + doi-chieu-server-chinh.ps1'
    '3' = 'Ca hai (SQL + file) - 2 bao cao'
    '4' = 'Chi TAT service nguy hiem (Veeam, SQL Agent, cloudbase-init, Zabbix...), khong kiem tra'
    '0' = 'Thoat'
}
Write-Host ''
foreach ($k in $menu.Keys) { Write-Host ("  {0}. {1}{2}" -f $k, $menu[$k], $(if ($k -eq $def) { '   <- de xuat' } else { '' })) -ForegroundColor $(if ($k -eq $def) { 'Green' } else { 'White' }) }
do { $c = Read-Host "Chon [Enter = $def]"; if (-not $c) { $c = $def } } until ($menu.Contains($c))
if ($c -eq '0') { return }

Write-Host ''
Write-Host '!!! Cac buoc sau TAT Veeam / SQL Agent / cloudbase-init / Zabbix tren may nay. CHI chay tren SERVER RESTORE.' -ForegroundColor Red
if ((Read-Host 'Day la SERVER RESTORE? Go RESTORE de tiep tuc') -cne 'RESTORE') { Write-Host 'Da huy. Khong thay doi gi.' -ForegroundColor Yellow; return }

if ($c -eq '4') {
    foreach ($svc in @(Get-Service -Name $safeNames -ErrorAction SilentlyContinue)) {
        $before = "$($svc.Status)/$($svc.StartType)"
        try { Stop-Service $svc.Name -Force -ErrorAction Stop } catch { Write-Warning "Khong stop duoc $($svc.Name): $_" }
        Set-Service $svc.Name -StartupType Disabled
        $a = Get-Service $svc.Name
        Write-Host ("  {0,-28} {1,-20} -> {2}/{3}" -f $svc.Name, $before, $a.Status, $a.StartType)
    }
    Write-Host 'Xong. Chay lai lenh nay va chon 1/2/3 khi muon kiem tra.' -ForegroundColor Green
    return
}

$inv = [Globalization.CultureInfo]::InvariantCulture; $bt = $null
while ($true) {
    $ans = Read-Host 'Gio cua ban backup dang restore (xem restore point tren portal, vd 2026-12-08 05:00) - Enter de bo qua'
    if (-not $ans) { break }
    $tmp = [datetime]::MinValue
    if ([datetime]::TryParse($ans, $inv, [Globalization.DateTimeStyles]::None, [ref]$tmp)) {
        $age = ((Get-Date) - $tmp).TotalDays
        if (($age -lt 0 -or $age -gt 120) -and (Read-Host ("Gio {0} cach hien tai {1:N0} ngay - dung khong? (y/N)" -f $tmp.ToString('yyyy-MM-dd HH:mm'), $age)) -notmatch '^(y|c)') { continue }
        $bt = $tmp; break
    }
    Write-Host 'Sai dinh dang, nhap lai theo kieu yyyy-MM-dd HH:mm' -ForegroundColor Yellow
}
$p = @{ Confirmed = $true; ExpectedBackupTime = $bt }
if ($c -in '1', '3') {
    try { & (Get-Remote 'Verify-Restore.ps1') @p } catch { Write-Host "Kiem tra SQL loi: $_" -ForegroundColor Red; try { Stop-Transcript | Out-Null } catch { } }
}
if ($c -in '2', '3') {
    $pf = $p.Clone(); if ($c -eq '3') { $pf.Tag = '_FILE' }
    try { & (Get-Remote 'Verify-Files.ps1') @pf } catch { Write-Host "Kiem tra file loi: $_" -ForegroundColor Red; try { Stop-Transcript | Out-Null } catch { } }
}
}
