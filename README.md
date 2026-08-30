# Backup Mailer

A small PowerShell tool for Windows Server that, on a schedule you choose:

1. **Compresses** the contents of a folder (e.g. `C:\WeeklyBackUps\`, subfolders included) into a single zip
2. **Emails** the zip to a configurable list of recipients
3. On a **successful send**, deletes the original files and **moves the zip** to a "sent" folder (e.g. `C:\WeeklyBackUpsSent\`)

Everything server-specific (folders, recipients, SMTP) lives in `config.json`, so the same repo deploys to any server. Multiple folders/recipient sets are supported via multiple "jobs".

**Safety note:** originals are deleted only *after* the email sends successfully. If the send fails, nothing is deleted and the next scheduled run retries automatically.

---

## Files

| File | Purpose |
|---|---|
| `Backup-AndEmail.ps1` | The worker: zip → verify → email → delete originals → move zip |
| `config.sample.json` | Template config — copy to `config.json` per server |
| `Install-BackupTask.ps1` | Creates the Windows scheduled task (pick day(s) + time) |
| `Set-SmtpPassword.ps1` | Stores the SMTP password encrypted (DPAPI) instead of plain text |
| `BackupMailer-GUI.ps1` | Desktop GUI: edit jobs/folders/recipients, SMTP settings, set the schedule, run now, view logs |

`config.json`, `logs/`, and `staging/` are git-ignored — they stay local to each server.

---

## Setup on a server

```powershell
# 1. Clone the repo (or pull updates later with git pull)
cd C:\
git clone https://github.com/YOURORG/backup-mailer.git BackupMailer
cd C:\BackupMailer

# 2. Create this server's config
copy config.sample.json config.json
notepad config.json     # set folders, recipients, SMTP settings

# 3. Store the SMTP password encrypted
#    (run as the same account the task will run as - see note in the script)
.\Set-SmtpPassword.ps1 -OutFile C:\BackupMailer\smtp-password.xml

# 4. Install the schedule - e.g. every Friday at 6 PM (run PowerShell as Administrator)
.\Install-BackupTask.ps1 -JobName WeeklyBackups -DaysOfWeek Friday -Time "18:00" -RunAsUser "DOMAIN\svc-backup"

# 5. Test it right now
Start-ScheduledTask -TaskName "BackupMailer-WeeklyBackups"
Get-Content .\logs\backup-mailer_*.log -Tail 30
```

To change the day or time later, just re-run step 4 with new values — it replaces the existing task.

## GUI (optional)

Everything above can also be done from a desktop GUI instead of editing JSON:

```powershell
# Run as Administrator if you'll be changing the schedule
powershell -ExecutionPolicy Bypass -File .\BackupMailer-GUI.ps1
```

Four tabs: **Jobs & Folders** (add jobs, browse to folders, recipients, Run Now with live output), **Email (SMTP)** (server settings + encrypted password storage), **Schedule** (day-of-week checkboxes + time picker, shows the existing task's last/next run), and **Logs**. It reads and writes the same `config.json`, so GUI and command line are interchangeable.

## Multiple folders / recipient lists

Add more entries to the `jobs` array in `config.json`. Each job has its own source folder, sent folder, recipients, and zip name prefix. Then either:

- Install **one task per job** with different schedules:
  `.\Install-BackupTask.ps1 -JobName GELReports -DaysOfWeek Monday -Time "07:00"`
- Or install one task with **no** `-JobName` to run all jobs at the same time.

Subfolders of `C:\WeeklyBackUps\` work fine as job sources, and the sent folder may live *inside* the source folder — the script automatically excludes it from zipping and deletion.

## SMTP notes

- **Microsoft 365:** `smtp.office365.com`, port `587`, SSL on. The mailbox needs **SMTP AUTH** enabled (Admin Center → user → Mail → Manage email apps → Authenticated SMTP). If MFA is on, use an app password.
- **Gmail / Google Workspace:** `smtp.gmail.com`, port `587`, SSL on, with an **app password** (regular passwords won't work).
- Attachment size is capped (default 25 MB, configurable per job via `maxAttachmentMB`). If a zip exceeds the cap, nothing is deleted and the zip is left in `staging\` so you can handle it manually — the log tells you.

## Updating servers

Push changes to GitHub, then on each server:

```powershell
cd C:\BackupMailer
git pull
```

Configs and stored passwords are untouched since they're git-ignored.

## Logs

Monthly log files in `logs\` show every run: file counts, zip size, recipients, and any errors. The script exits non-zero on failure, so Task Scheduler's "Last Run Result" also reflects problems.
