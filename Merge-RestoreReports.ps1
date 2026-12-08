<#
 Hoàn thiện & gộp báo cáo kiểm tra restore.

 1. Với mỗi server: chép ảnh chụp kết quả đối chiếu trên SERVER CHÍNH (.png/.jpg) vào thư mục RestoreCheck_* của server đó.
 2. Gom các thư mục RestoreCheck_* vào 1 chỗ (vd D:\RestoreReports\2026-12), rồi chạy:
      powershell -ExecutionPolicy Bypass -File .\Merge-RestoreReports.ps1 -Path "D:\RestoreReports\2026-12"
    (Cũng chạy được cho 1 server: -Path trỏ thẳng vào thư mục RestoreCheck_* đó.)

 Kết quả:
   - Mỗi thư mục server: report-final.html = báo cáo restore + phụ lục ảnh đối chiếu server chính.
   - TONG-HOP.html: bảng tổng hợp + ảnh đối chiếu của từng server (1 file duy nhất, in ra PDF để nộp).
   - TONG-HOP.csv: mở bằng Excel.
#>
param([Parameter(Mandatory)][string]$Path)
function Enc($v) { [System.Net.WebUtility]::HtmlEncode([string]$v) }
function Get-ImgTags($dir) {
    @(Get-ChildItem $dir -File | Where-Object { $_.Extension -match '^\.(png|jpe?g)$' } | Sort-Object Name | ForEach-Object {
        $mime = if ($_.Extension -eq '.png') { 'image/png' } else { 'image/jpeg' }
        $b64 = [Convert]::ToBase64String([IO.File]::ReadAllBytes($_.FullName))
        "<figure><img src='data:$mime;base64,$b64'><figcaption>$(Enc $_.Name) - chụp lúc $($_.LastWriteTime.ToString('yyyy-MM-dd HH:mm'))</figcaption></figure>"
    })
}
$imgCss = 'figure{margin:10px 0;page-break-inside:avoid}figure img{max-width:100%;border:1px solid #d0d7de}figcaption{font-size:11px;color:#57606a}'

$rows = @(Get-ChildItem $Path -Recurse -Filter summary.csv | ForEach-Object {
    $dir = $_.Directory
    $s = Import-Csv $_.FullName -Encoding UTF8
    $imgs = Get-ImgTags $dir.FullName
    # report-final.html = report.html + phụ lục ảnh đối chiếu
    $rep = Join-Path $dir.FullName 'report.html'
    if (Test-Path $rep) {
        $html = [IO.File]::ReadAllText($rep, [Text.Encoding]::UTF8)
        $appx = if ($imgs.Count) { $imgs -join "`n" } else { "<p style='color:#cf222e;font-weight:700'>CHƯA CÓ ảnh chụp kết quả đối chiếu trên server chính.</p>" }
        $appx = "<style>$imgCss</style><h2 style='page-break-before:always'>7. Phụ lục: kết quả chạy doi-chieu-server-chinh.sql trên SERVER CHÍNH</h2>" +
                "<p>KẾT QUẢ 1 = kết luận (ĐƯỢC DUYỆT khi mọi bản ghi mẫu của bản restore tồn tại trên server chính với đúng khoá và đúng thời gian). KẾT QUẢ 2 = chi tiết từng bản ghi.</p>" + $appx
        $html = $html -replace '</body>', ($appx + '</body>')
        [IO.File]::WriteAllText((Join-Path $dir.FullName 'report-final.html'), $html, (New-Object Text.UTF8Encoding $true))
    }
    $s | Add-Member -NotePropertyName Folder -NotePropertyValue $dir.FullName -PassThru |
         Add-Member -NotePropertyName ProdCheck -NotePropertyValue $(if ($imgs.Count) { "Có $($imgs.Count) ảnh" } else { 'CHƯA CÓ' }) -PassThru |
         Add-Member -NotePropertyName Images -NotePropertyValue $imgs -PassThru
} | Sort-Object Server)
if (-not $rows.Count) { Write-Warning "Khong tim thay summary.csv trong $Path"; return }

$outDir = if (Test-Path (Join-Path $Path 'summary.csv')) { Split-Path $Path } else { $Path }
$rows | Select-Object Server, SqlServerName, IP, ExpectedBackup, SnapshotPoint, LatestData, LatestSource, Databases, CheckedAt, Verdict, ProdCheck, Reasons, CheckedBy |
    Export-Csv (Join-Path $outDir 'TONG-HOP.csv') -NoTypeInformation -Encoding UTF8
$color = @{ 'ĐẠT' = '#1a7f37'; 'KHÔNG ĐẠT' = '#cf222e'; 'CẦN ĐỐI CHIẾU' = '#9a6700' }
$i = 0
$tr = ($rows | ForEach-Object { $i++
    $pc = if ($_.ProdCheck -eq 'CHƯA CÓ') { "<b style='color:#cf222e'>CHƯA CÓ</b>" } else { Enc $_.ProdCheck }
    "<tr><td>$i</td><td><b>$(Enc $_.Server)</b><br><small>$(Enc $_.IP)</small></td><td>$(Enc $_.ExpectedBackup)</td><td>$(Enc $_.SnapshotPoint)</td><td><b>$(Enc $_.LatestData)</b><br><small>$(Enc $_.LatestSource)</small></td><td>$(Enc $_.Databases)</td><td>$(Enc $_.CheckedAt)</td><td style='color:#fff;background:$($color[$_.Verdict])'><b>$(Enc $_.Verdict)</b></td><td>$pc</td><td><small>$(Enc $_.Reasons)</small></td></tr>"
}) -join "`n"
$i = 0
$sections = ($rows | ForEach-Object { $i++
    $body = if ($_.Images.Count) { $_.Images -join "`n" } else { "<p style='color:#cf222e;font-weight:700'>CHƯA CÓ ảnh đối chiếu trên server chính.</p>" }
    "<h2 style='page-break-before:always'>$i. $(Enc $_.Server) - kết quả đối chiếu trên server chính</h2><p>Kết luận kiểm tra trên bản restore: <b>$(Enc $_.Verdict)</b> &nbsp;|&nbsp; Dữ liệu mới nhất: <b>$(Enc $_.LatestData)</b> &nbsp;|&nbsp; Chi tiết: $(Enc (Split-Path $_.Folder -Leaf))\report-final.html</p>$body"
}) -join "`n"
$ok = @($rows | Where-Object Verdict -eq 'ĐẠT').Count
$noProd = @($rows | Where-Object ProdCheck -eq 'CHƯA CÓ').Count
@"
<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8"><title>Tổng hợp kiểm tra restore</title>
<style>body{font-family:Segoe UI,Arial;font-size:13px;margin:24px}table{border-collapse:collapse;width:100%}th,td{border:1px solid #d0d7de;padding:5px 7px;text-align:left;vertical-align:top}th{background:#f6f8fa}h2{font-size:15px;border-bottom:2px solid #d0d7de;padding-bottom:3px}$imgCss
.sign{margin-top:40px;display:flex;justify-content:space-around;text-align:center}.sign div{width:40%}@media print{body{margin:10mm}tr{page-break-inside:avoid}}</style></head><body>
<h1 style="font-size:20px">TỔNG HỢP KIỂM TRA KHÔI PHỤC BACKUP</h1>
<p>Ngày lập: <b>$((Get-Date).ToString('yyyy-MM-dd HH:mm'))</b> &nbsp;|&nbsp; Tổng số server: <b>$($rows.Count)</b> &nbsp;|&nbsp; Đạt: <b>$ok</b> &nbsp;|&nbsp; Không đạt / cần đối chiếu: <b>$($rows.Count - $ok)</b> &nbsp;|&nbsp; Thiếu ảnh đối chiếu server chính: <b>$noProd</b></p>
<table><tr><th>#</th><th>Server</th><th>Giờ bản backup</th><th>Thời điểm chụp</th><th>Dữ liệu mới nhất</th><th>Số DB</th><th>Ngày kiểm tra</th><th>Kết luận (restore)</th><th>Đối chiếu server chính</th><th>Ghi chú</th></tr>
$tr
</table>
<div class="sign"><div>Người kiểm tra<br><br><br><br>.............................</div><div>Người phê duyệt<br><br><br><br>.............................</div></div>
$sections
</body></html>
"@ | Out-File (Join-Path $outDir 'TONG-HOP.html') -Encoding utf8
Write-Host "Da tao: $(Join-Path $outDir 'TONG-HOP.html')  (+ report-final.html trong tung thu muc server)" -ForegroundColor Green
if ($noProd) { Write-Host "Luu y: $noProd server chua co anh doi chieu server chinh." -ForegroundColor Yellow }
