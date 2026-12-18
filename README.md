# disk-and-pst-monitor

One read-only PowerShell check for the two things that actually fill a Windows workstation: the system drive, and an Outlook PST that grows on the data partition. Console table, CSV and HTML report, exit codes for Task Scheduler, optional alerts.

## What it checks

**Disks** — every ready local fixed disk, or only the letters you name:

- total, free, free %, used %
- status against two thresholds at once: a percentage of free space and an absolute amount of free space
- defaults: warning below **15% free or 10 GB free**, critical below **5 GB free**

**PST files** — found from three places, de-duplicated:

1. the Outlook profile in the registry (`PathToPersonalFolders` under `HKCU:\Software\Microsoft\Office\<ver>\Outlook\Profiles`)
2. the usual folders: `%LOCALAPPDATA%\Microsoft\Outlook`, `%USERPROFILE%\Documents\Outlook Files`, `%APPDATA%\Microsoft\Outlook`
3. any folder you pass with `-PstFolder`

For each one: full path, size, last write time, free space on the disk it sits on, and a status that follows that disk. A 40 GB PST on a disk with 6 GB left is the case this is for.

## Usage

```powershell
# Defaults: all fixed disks, all PSTs it can find, thresholds 15% / 10 GB / 5 GB
.\Invoke-DiskPstMonitor.ps1

# Only C: and D:, stricter thresholds, report to a fixed path
.\Invoke-DiskPstMonitor.ps1 -DriveLetter C,D -WarnPercent 20 -WarnFreeGB 15 -OutputPath D:\Reports\disks

# See the report without touching the machine (built-in sample data)
.\Invoke-DiskPstMonitor.ps1 -DemoData

# Alert on Teams/Slack webhook and by email when a threshold is crossed
.\Invoke-DiskPstMonitor.ps1 -WebhookUrl 'https://example.invalid/hook' -EmailTo 'it@contoso.com' -EmailFrom 'monitor@contoso.com' -SmtpServer 'smtp.contoso.com' -SmtpPort 587 -UseSsl
```

Output defaults to `disk-pst-report-<yyyy-MM-dd-HHmm>.csv` and `.html`. Missing folders in `-OutputPath` are created.

### Exit codes

| Code | Meaning |
| --- | --- |
| 0 | OK |
| 1 | Warning |
| 2 | Critical |

### Task Scheduler

Run it daily and let the exit code carry the result:

```
powershell.exe -NoProfile -ExecutionPolicy Bypass -File C:\Tools\Invoke-DiskPstMonitor.ps1 -Quiet -OutputPath C:\Reports\disk-pst
```

Trigger daily, "Run whether user is logged on or not", and set the task to stop after a few minutes. `-Quiet` keeps the console empty; the CSV, HTML, alert and exit code still work.

### Alerts

- **Email** — `-EmailTo`, `-EmailFrom`, `-SmtpServer`, `-SmtpPort`, `-UseSsl` (uses `Send-MailMessage`; if your relay needs modern auth, point the webhook at your own sender instead).
- **Webhook** — `-WebhookUrl`, posts `{"text": "..."}` with the failing items.
- **Event log** — `-WriteEventLog` writes to the Application log with source `DiskPstMonitor`. If the source is not registered the script says how to register it once (`New-EventLog`) and carries on; it never needs admin to run.

Alerts fire only on warning or critical, and the message names the disks and PSTs that failed, not the whole report.

## What it prints

Real output of `-DemoData` (built-in sample data, so it runs on any machine):

```
Disk and PST report - DEMO-PC (sample data) - 2026-12-18 19:15 UTC
Overall: Critical

Disks:

Name Total  Free   FreePct UsedPct Status
---- -----  ----   ------- ------- ------
C:\  240 GB 3.4 GB    1.40   98.60 Critical
D:\  931 GB 214 GB   23.00   77.00 OK
E:\  465 GB 44 GB     9.50   90.50 Warning

PST files:

Path                                          Size    DriveFree Status
----                                          ----    --------- ------
D:\Outlook\contoso.com\ahmed ACME 12-2026.pst 18.4 GB 214 GB    OK
E:\Archive\old-mail.pst                       41.2 GB 44 GB     OK
```

Exit code for that run: `2` (critical), which is what Task Scheduler sees.

## Self-test

```powershell
.\Invoke-DiskPstMonitor.ps1 -SelfTest
```

25 checks over the logic: size formatting, threshold decisions (percentage and absolute, custom values, a zero-size disk that must not divide by zero), PST status following its host disk, worst-status reduction, HTML escaping. It runs on any platform, no disks or PSTs needed.

`-DemoData` runs the full pipeline on sample data and produces a real CSV and HTML, so you can see exactly what the report looks like before you schedule it.

## Limits

- Read-only. It never deletes, moves, compacts or archives anything. If a PST needs shrinking, that is a separate, deliberate job.
- PST discovery covers Outlook classic profiles. The new Outlook for Windows does not use PST files, so nothing is found there.
- `last write time` is when Outlook last wrote the file, not when the mailbox was last used.
- Disk status uses `DriveInfo`, so it sees what the logged-on user sees, including mapped volumes mounted as folders only if they are fixed drives.

## License

MIT. See [LICENSE](LICENSE).
