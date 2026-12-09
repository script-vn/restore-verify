# Bootstrap - gop bao cao (PowerShell):
#   irm https://raw.githubusercontent.com/script-vn/restore-verify/main/merge.ps1 | iex
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
$u = 'https://raw.githubusercontent.com/script-vn/restore-verify/main/Merge-RestoreReports.ps1'
$s = (Invoke-RestMethod -Uri $u -UseBasicParsing).TrimStart([char]0xFEFF)
$p = Read-Host 'Thu muc chua cac RestoreCheck_* (Enter = Desktop)'
if (-not $p) { $p = [Environment]::GetFolderPath('Desktop') }
& ([scriptblock]::Create($s)) -Path $p.Trim().Trim('"')
