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

It detects SQL Server / IIS / application services and shows a menu: 1 = database check, 2 = file check, 3 = both, 4 = only stop risky services (Enter = suggested). Then it asks for the backup time, and for a SQL login if Windows auth is not sysadmin. Quick mode by default (indexed date columns only); add DBCC CHECKDB with `-CheckDb` when running the file directly.

## What it does

1. **Safety**: stops + disables SQL Agent, Veeam services, cloudbase-init, windows_exporter, Zabbix agent, Database Mail
   (so the restored copy cannot run jobs/backups/mail against production). Remote-access tools are not touched.
2. **Evidence**: server info, snapshot point (last Windows event before restore boot), per-database state,
   size, backup history (msdb), latest datetime values found in user tables.
3. **Quick file check** (seconds): database + files ONLINE, `msdb.dbo.suspect_pages` empty, no error 823/824/825 in SQL errorlog, `DBCC CHECKALLOC`, last known good CHECKDB from the boot page.
4. **Verdict**: PASS if all quick checks pass (and CHECKDB OK if run) and latest data >= backup time - 24h.
5. **Output**: `Desktop\RestoreCheck_<COMPUTER>_<time>\` -> `report.html`, `summary.csv`, `databases.csv`, `latest-data.csv`, `log.txt`.

Read-only on data (`SELECT ... WITH (NOLOCK)`). Only service start modes are changed.

## Servers without SQL Server (app / portal / file servers)

`run.ps1` detects that no SQL Server service exists and runs `Verify-Files.ps1` instead:

1. Same safety step (Veeam, cloudbase-init, Zabbix, windows_exporter).
2. Finds application folders from the paths of non-system services (and IIS sites), scans them.
3. Evidence: newest files that existed before the restore booted (top 15 folders), application services and their state.
4. Picks the newest sample files (max 2 per folder) and stores their SHA256 in `doi-chieu-server-chinh.ps1`.
5. Run that file on the **production** server: `powershell -ExecutionPolicy Bypass -File .\doi-chieu-server-chinh.ps1`.
   It hashes the same number of bytes of each file on production (log files that grew after the backup still match).
   APPROVED = at least 3 files match and no file differs. It refuses to run on the restored copy itself (registry marker).
   Copy the generated `ket-qua-doi-chieu_*.html` into the `RestoreCheck_*` folder - the merge embeds it (no screenshot needed).

## Final report (with production screenshots)

1. Put the production comparison result into each server's `RestoreCheck_*` folder: `ket-qua-doi-chieu_*.html` (file check) or screenshots `.png`/`.jpg` (SQL / SSMS).
2. Collect all `RestoreCheck_*` folders into one directory, then run:

```powershell
irm https://raw.githubusercontent.com/script-vn/restore-verify/main/merge.ps1 | iex
```
It asks for the folder (Enter = Desktop). Or with a fixed folder:

```powershell
irm https://raw.githubusercontent.com/script-vn/restore-verify/main/Merge-RestoreReports.ps1 -OutFile .\Merge-RestoreReports.ps1
powershell -ExecutionPolicy Bypass -File .\Merge-RestoreReports.ps1 -Path "D:\RestoreReports\2026-12"
```

Creates `report-final.html` per server (restore report + screenshot appendix), and `TONG-HOP.html` / `TONG-HOP.csv`
(summary table, sign-off block, screenshots of every server - print to PDF).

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
