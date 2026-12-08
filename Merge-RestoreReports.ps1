<#
 Gộp kết quả nhiều server thành 1 bảng tổng hợp.
 Copy các thư mục RestoreCheck_* về 1 chỗ (vd D:\RestoreReports\2026-12), rồi chạy:
   powershell -ExecutionPolicy Bypass -File .\Merge-RestoreReports.ps1 -Path "D:\RestoreReports\2026-12"
 Kết quả: TONG-HOP.html + TONG-HOP.csv trong thư mục đó.
#>
param([Parameter(Mandatory)][string]$Path)
$rows = @(Get-ChildItem $Path -Recurse -Filter summary.csv | ForEach-Object {
    $s = Import-Csv $_.FullName -Encoding UTF8
    $s | Add-Member -NotePropertyName Folder -NotePropertyValue $_.Directory.Name -PassThru
} | Sort-Object Server)
if (-not $rows.Count) { Write-Warning "Khong tim thay summary.csv trong $Path"; return }
$rows | Export-Csv (Join-Path $Path 'TONG-HOP.csv') -NoTypeInformation -Encoding UTF8
function Enc($v) { [System.Net.WebUtility]::HtmlEncode([string]$v) }
$color = @{ 'ĐẠT' = '#1a7f37'; 'KHÔNG ĐẠT' = '#cf222e'; 'CẦN ĐỐI CHIẾU' = '#9a6700' }
$i = 0
$tr = ($rows | ForEach-Object { $i++
  "<tr><td>$i</td><td><b>$(Enc $_.Server)</b><br><small>$(Enc $_.IP)</small></td><td>$(Enc $_.ExpectedBackup)</td><td>$(Enc $_.SnapshotPoint)</td><td><b>$(Enc $_.LatestData)</b><br><small>$(Enc $_.LatestSource)</small></td><td>$(Enc $_.Databases)</td><td>$(Enc $_.CheckedAt)</td><td style='color:#fff;background:$($color[$_.Verdict])'><b>$(Enc $_.Verdict)</b></td><td><small>$(Enc $_.Reasons)</small></td><td><a href='$(Enc $_.Folder)/report.html'>Chi tiết</a></td></tr>"
}) -join "`n"
$ok = @($rows | Where-Object Verdict -eq 'ĐẠT').Count
@"
<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8"><title>Tổng hợp kiểm tra restore</title>
<style>body{font-family:Segoe UI,Arial;font-size:13px;margin:24px}table{border-collapse:collapse;width:100%}th,td{border:1px solid #d0d7de;padding:5px 7px;text-align:left;vertical-align:top}th{background:#f6f8fa}</style></head><body>
<h1 style="font-size:20px">TỔNG HỢP KIỂM TRA KHÔI PHỤC BACKUP</h1>
<p>Ngày lập: <b>$((Get-Date).ToString('yyyy-MM-dd HH:mm'))</b> &nbsp;|&nbsp; Tổng số server: <b>$($rows.Count)</b> &nbsp;|&nbsp; Đạt: <b>$ok</b> &nbsp;|&nbsp; Không đạt / cần đối chiếu: <b>$($rows.Count - $ok)</b></p>
<table><tr><th>#</th><th>Server</th><th>Giờ bản backup</th><th>Thời điểm chụp</th><th>Dữ liệu mới nhất</th><th>Số DB</th><th>Ngày kiểm tra</th><th>Kết luận</th><th>Ghi chú</th><th></th></tr>
$tr
</table></body></html>
"@ | Out-File (Join-Path $Path 'TONG-HOP.html') -Encoding utf8
Write-Host "Da tao: $(Join-Path $Path 'TONG-HOP.html')" -ForegroundColor Green
