# Scheduled Archive Sync — Setup

One-time setup for the hands-off nightly sync. Three parts: the Unraid container
(docker-compose), the Unraid import watcher, and the PC scheduled task. Scripts
live in `scripts/`, the compose file in `deploy/`. Design and rationale:
[scheduled-sync-plan.md](scheduled-sync-plan.md).

Dropbox share: `\\192.168.1.25\archives\outlook-email-archiver`
→ Unraid host dir `/mnt/user/archives/outlook-email-archiver`
→ mounted into the container at `/app/imports`.

---

## 1. Unraid — deploy the container with docker-compose

The container runs from [`deploy/docker-compose.yml`](../deploy/docker-compose.yml)
via the **Docker Compose Manager** plugin (Apps → search "Compose Manager") — not
the hand-edited Unraid XML template. Editing a container whose template has become
a `backup_*.xml` (the URL shows `xmlTemplate=edit:...backup_`) silently reverts, so
compose is the source of truth.

The compose file bakes in the two settings a plain install misses:

- **`Api__Enabled=true`** — turns on the read-only REST API that `verify` and the
  incremental export need. It is **off by default**, and a container recreate drops
  it. A **404** on `/api/v1/emails` means the API is disabled (a bad key is 401).
- **`/app/imports`** ← the dropbox share — where the watcher reads imports.

It defines only `mail-archiver` and connects to your **existing** Postgres at
`192.168.1.25:5001`; it does not start a database (a second one would be empty).

Steps:
1. If the old XML-template `mail-archiver` container still exists, **Remove** it
   (keep the image and the Postgres container) so the name and host port 5150 are free.
2. Compose Manager → **Add New Stack** → paste `deploy/docker-compose.yml`.
3. Fill the two masked secrets from your old container's variables: the whole
   `ConnectionStrings__DefaultConnection` value (DB user + password) and
   `Authentication__Password`.
4. **Compose Up.** (Image is `:latest` — never pin it.)

**Confirm the container name** (the watcher uses `mail-archiver`):
```bash
docker ps --format '{{.Names}}'
```
If it differs, edit `CONTAINER=` at the top of the watcher script in step 2.

**Confirm the CLI import exists** (safe — imports nothing, just prints usage):
```bash
docker exec -w /app mail-archiver dotnet /app/MailArchiver.dll --import-eml
```
Expect `ERROR: --file <path> is required for EML import`. That's success.

The API itself is confirmed by the first `sync.ps1` run: if verify reports
`query errors: 1` with a 404, `Api__Enabled` did not take — recheck the compose env.

---

## 2. Unraid — install the import watcher

Needs the **User Scripts** plugin (Apps → search "User Scripts").

1. Settings → **User Scripts** → **Add New Script**, name it `mail-import-watcher`.
2. Click the gear → **Edit Script**, and paste the entire contents of
   [`scripts/unraid-import-watcher.sh`](../scripts/unraid-import-watcher.sh).
3. **Save**.
4. Set its schedule → **Custom**, cron: `*/15 * * * *` (every 15 minutes).

It imports each `*.zip` in the dropbox, moves successes to `done/` and failures
to `failed/`, and logs to `import.log` in the dropbox. A lock file stops two runs
overlapping. (A zip in `failed/` with a "No such container" log line means the
`CONTAINER=` name doesn't match — see step 1.)

---

## 3. PC — schedule the sync

Run this **once** in PowerShell to register both tasks. They are registered to
run **only while you are logged on** (Interactive logon), in your own desktop
session. That is required, not a convenience: see the warning below.

```powershell
# Your normal (non-admin) Windows account. If this shell runs as a separate
# admin account, type the normal account here instead.
$me = "$env:USERDOMAIN\$env:USERNAME"
$ps = 'D:\Github\outlook-mail-archiver\scripts\sync.ps1'
$p  = New-ScheduledTaskPrincipal -UserId $me -LogonType Interactive -RunLevel Limited

# Nightly incremental — 2:00 AM daily
$a1 = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$ps`""
$t1 = New-ScheduledTaskTrigger -Daily -At 2:00AM
Register-ScheduledTask -TaskName 'MailArchiver Sync (daily)' -Action $a1 -Trigger $t1 -Principal $p -Force

# Full sweep (integrity backstop) — 3:00 AM every fourth Sunday
$a2 = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$ps`" -Full"
$t2 = New-ScheduledTaskTrigger -Weekly -WeeksInterval 4 -DaysOfWeek Sunday -At 3:00AM
Register-ScheduledTask -TaskName 'MailArchiver Sync (full sweep)' -Action $a2 -Trigger $t2 -Principal $p -Force
```

If it answers `Access is denied`, run it from an Administrator PowerShell.

Check the result; both rows must say `Interactive`:

```powershell
Get-ScheduledTask 'MailArchiver Sync*' | ft TaskName,State,@{n='User';e={$_.Principal.UserId}},@{n='Logon';e={$_.Principal.LogonType}}
```

> **Never register these tasks with a stored password** (`-User ... -Password ...`,
> or "Run whether user is logged on or not" in the Task Scheduler UI). Such a
> task runs in the background session 0, where the Outlook open on your desktop
> cannot be reached. Before the guard in `outlook_com.py` existed, the export
> then started a second, invisible Outlook and waited on it forever: no error,
> no new mail, for as long as nobody looked. The export now refuses to run in
> session 0 and says why.
>
> Tasks already registered the old way can be switched in place, from an
> Administrator PowerShell:
>
> ```powershell
> 'MailArchiver Sync (daily)','MailArchiver Sync (full sweep)' | % {
>   $t = Get-ScheduledTask $_
>   $p = New-ScheduledTaskPrincipal -UserId $t.Principal.UserId -LogonType Interactive -RunLevel Limited
>   Set-ScheduledTask -TaskName $_ -Principal $p
> }
> ```

The daily task: verify the previous drop → `export --incremental` → drop the new
ZIP. The full sweep re-exports everything (dedup makes the re-import mostly skips)
so back-dated or moved mail outside the 14-day overlap can't be missed.

Logs: `D:\mail-archive-staging\sync-logs\sync-YYYYMMDD.log`.

**You must be logged on and Outlook must be running** (classic desktop, not new
Outlook) when the task fires — the export reads it over COM. A locked screen is
fine; being signed out is not. If the PC may be asleep at 2 AM, tick *"Wake the
computer to run this task"* in Task Scheduler → the task → Conditions.

> **Elevation matters.** The export attaches to Outlook over COM, and Windows
> blocks that across an elevation boundary: an **Administrator** PowerShell cannot
> connect to a non-elevated Outlook ("Could not connect to a running classic
> Outlook" even when it is open). Always run `sync.ps1` manually from a **normal,
> non-admin** PowerShell. The scheduled task registers with `-RunLevel Limited`
> (non-elevated), so it already matches Outlook.

### Running it more often (hourly)

Out of the box a run is far too slow to schedule often. `verify` and
`export --incremental` both need to know which Message-IDs the archive holds, and
over the REST API that is one call per archived message behind the archive's rate
limit (120 a minute by default): about 20 minutes for the export's two-week
window, and several hours for `verify`, which reads the whole account.

Give the tool the archive's database connection and both read that index in a
single query instead, so a run takes minutes. This is the same `db_connection`
setting the pruner uses:

1. Install the driver into the venv:
   `D:\Github\outlook-mail-archiver\.venv\Scripts\pip install -e "D:\Github\outlook-mail-archiver[db]"`
2. In `config.toml` under `[mail_archiver]`, set `db_connection` to the archive
   container's `ConnectionStrings__DefaultConnection` value (or put it in the
   `OMA_ARCHIVE_DB` environment variable).
3. Run `sync.ps1` once by hand. The log must show
   `archive index read from database` twice (verify, then export). If it says
   `falling back to the API index`, fix that first: an hourly schedule on the API
   index just queues up behind one multi-hour run.

Then switch the main task to an hourly trigger, from an Administrator PowerShell:

```powershell
$ps = 'D:\Github\outlook-mail-archiver\scripts\sync.ps1'
$a  = New-ScheduledTaskAction -Execute 'conhost.exe' -Argument "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$ps`""
$t  = New-ScheduledTaskTrigger -Once -At '12:30AM' -RepetitionInterval (New-TimeSpan -Hours 1)
Set-ScheduledTask -TaskName 'MailArchiver Sync (daily)' -Action $a -Trigger $t
```

- It runs at half past every hour, clear of the 3:00 AM full sweep. The task
  keeps its old name.
- `conhost.exe --headless` keeps the hourly run from flashing a console window on
  the desktop, which an Interactive-logon task otherwise does.
- `sync.ps1` holds a lock while it runs. If a run is still going when the next
  one starts (or the full sweep is running), the newcomer logs
  `another sync run is in progress; skipping this one` and exits.
- A run that finds no new mail deletes its empty package folder and logs
  `sync run done (no new mail)`.
- New mail reaches the archive within the hour plus up to 15 minutes for the
  Unraid watcher.

To go back to once a night, set the trigger again with
`New-ScheduledTaskTrigger -Daily -At 2:00AM`.

---

## 4. First-run test

Run from a **non-admin** PowerShell, with classic Outlook open:

```powershell
D:\Github\outlook-mail-archiver\scripts\sync.ps1
```

The very first run re-verifies the large initial backfill package, which can take
a few hours (it reads every archived message once). To test the export+drop path
immediately and let the fast verify happen on the next scheduled run, add
`-SkipVerify`:

```powershell
D:\Github\outlook-mail-archiver\scripts\sync.ps1 -SkipVerify
```

Then within ~15 min check the archive got the new mail:
- Unraid: `cat /mnt/user/archives/outlook-email-archiver/import.log` and that the
  zip moved to `done/`.
- Next PC run (or run `sync.ps1` again): the verify step should report the dropped
  mail present and advance the watermark.

If a zip lands in `failed/`, the reason is in `import.log`.

---

## 5. If mail stops arriving

Start on the PC, in a normal PowerShell:

```powershell
Get-ScheduledTaskInfo 'MailArchiver Sync (daily)' | fl LastRunTime,LastTaskResult
Get-ChildItem D:\mail-archive-staging\sync-logs | sort LastWriteTime | select -Last 1 | Get-Content -Tail 15
```

| What you see | What it means |
| --- | --- |
| Log ends with `=== sync run done ===` | The PC side is fine. Look at `import.log` and `failed/` on Unraid. |
| `outlook error: This process is in Windows session 0` | The task is not on Interactive logon. Fix it as in section 3. |
| `outlook error: Classic Outlook ... is not running in this Windows session` | Outlook was closed, or you were signed out, when the task fired. |
| `LastTaskResult 267009` hours after the start, log stops at `export --incremental` | A run is hung. `Get-Process python,OUTLOOK \| ft Name,Id,SessionId,StartTime` shows what is stuck; stop the task and those processes. |
| `ignoring N incomplete package folder(s)` | Leftovers of killed or hung runs in the staging folder. Harmless; they can be deleted. |
| `falling back to the API index` | The archive database could not be read (driver missing, wrong `db_connection`, database down). The run still works but takes hours. |
| `another sync run is in progress; skipping this one` on every run | A run is stuck holding the lock. Look for a hung run as above. |

A hung run also blocks later runs: Task Scheduler does not start a new instance
while one is still running.
