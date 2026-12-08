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

The script asks for the backup time and SQL login if Windows auth is not sysadmin. Quick mode by default (indexed date columns only); add DBCC CHECKDB with `-CheckDb` when running the file directly.

## What it does

1. **Safety**: stops + disables SQL Agent, Veeam services, cloudbase-init, windows_exporter, Database Mail
   (so the restored copy cannot run jobs/backups/mail against production). Remote-access tools are not touched.
2. **Evidence**: server info, snapshot point (last Windows event before restore boot), per-database state,
   size, backup history (msdb), latest datetime values found in user tables.
3. **Quick file check** (seconds): database + files ONLINE, `msdb.dbo.suspect_pages` empty, no error 823/824/825 in SQL errorlog, `DBCC CHECKALLOC`, last known good CHECKDB from the boot page.
4. **Verdict**: PASS if all quick checks pass (and CHECKDB OK if run) and latest data >= backup time - 24h.
5. **Output**: `Desktop\RestoreCheck_<COMPUTER>_<time>\` -> `report.html`, `summary.csv`, `databases.csv`, `latest-data.csv`, `log.txt`.

Read-only on data (`SELECT ... WITH (NOLOCK)`). Only service start modes are changed.

## Combine many servers

Collect all `RestoreCheck_*` folders into one directory, then:

```powershell
powershell -ExecutionPolicy Bypass -File .\Merge-RestoreReports.ps1 -Path "D:\RestoreReports\2026-12"
```

Creates `TONG-HOP.html` + `TONG-HOP.csv`.

## Independent evidence: compare with production

The script auto-selects the most active tables (latest timestamps close to backup time, indexed date column),
counts rows from 1 day before the latest restored record up to the backup time minus 10 minutes, using each column's native type (datetimeoffset time zones handled), and writes
`doi-chieu-server-chinh.sql` into the report folder.

Open that file in SSMS connected to the **production** server and press F5 (read-only, `WITH (NOLOCK)`, index seeks).
It recounts with identical filters and prints **KHỚP / LỆCH** (match / mismatch) per table, plus the 5 latest
records to compare against the "sample data" section of the restore report. Screenshot it for the report.

**Approval rule (result set 1):** `ĐƯỢC DUYỆT` (approved) when every sample record taken from the restore
(5 latest records before the backup time, per compared table) exists on production with the same primary key
and the same timestamp. Result set 2 lists each record; result set 3 is the row-count comparison (informational).
