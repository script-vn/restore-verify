# restore-verify

PowerShell script to verify a restored Windows + SQL Server backup and produce an evidence report (HTML/CSV).

## Run (on the restored server, PowerShell **Run as administrator**)

```powershell
irm https://raw.githubusercontent.com/script-vn/restore-verify/main/run.ps1 | iex
```

Older Windows Server (TLS error):

```powershell
[Net.ServicePointManager]::SecurityProtocol='Tls12'; irm https://raw.githubusercontent.com/script-vn/restore-verify/main/run.ps1 | iex
```

The script asks for the backup time, optional DBCC CHECKDB, and SQL login if Windows auth is not sysadmin.

## What it does

1. **Safety**: stops + disables SQL Agent, Veeam services, cloudbase-init, windows_exporter, Database Mail
   (so the restored copy cannot run jobs/backups/mail against production). Remote-access tools are not touched.
2. **Evidence**: server info, snapshot point (last Windows event before restore boot), per-database state,
   size, backup history (msdb), latest datetime values found in user tables.
3. **Verdict**: PASS if all databases are ONLINE (and CHECKDB OK if run) and latest data >= backup time - 24h.
4. **Output**: `Desktop\RestoreCheck_<COMPUTER>_<time>\` -> `report.html`, `summary.csv`, `databases.csv`, `latest-data.csv`, `log.txt`.

Read-only on data (`SELECT ... WITH (NOLOCK)`). Only service start modes are changed.

## Combine many servers

Collect all `RestoreCheck_*` folders into one directory, then:

```powershell
powershell -ExecutionPolicy Bypass -File .\Merge-RestoreReports.ps1 -Path "D:\RestoreReports\2026-12"
```

Creates `TONG-HOP.html` + `TONG-HOP.csv`.
