# Bootstrap - chay tren server restore (PowerShell Run as administrator):
#   irm https://raw.githubusercontent.com/script-vn/restore-verify/main/run.ps1 | iex
# May co SQL Server -> Verify-Restore.ps1 (kiem tra database); khong co SQL -> Verify-Files.ps1 (kiem tra file)
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
$hasSql = @(Get-Service -Name 'MSSQLSERVER', 'MSSQL$*' -ErrorAction SilentlyContinue).Count -gt 0
$f = if ($hasSql) { 'Verify-Restore.ps1' } else { 'Verify-Files.ps1' }
if (-not $hasSql) { Write-Host 'Khong thay SQL Server tren may nay -> kiem tra theo FILE (Verify-Files.ps1)' -ForegroundColor Cyan }
$u = 'https://raw.githubusercontent.com/script-vn/restore-verify/main/' + $f
$s = (Invoke-RestMethod -Uri $u -UseBasicParsing).TrimStart([char]0xFEFF)
& ([scriptblock]::Create($s))
