# Bootstrap - chay tren server restore (PowerShell Run as administrator):
#   irm https://raw.githubusercontent.com/script-vn/restore-verify/main/run.ps1 | iex
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
$u = 'https://raw.githubusercontent.com/script-vn/restore-verify/main/Verify-Restore.ps1'
$s = (Invoke-RestMethod -Uri $u -UseBasicParsing).TrimStart([char]0xFEFF)
& ([scriptblock]::Create($s))
