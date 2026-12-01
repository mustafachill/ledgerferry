# Troubleshooting

## Exit codes

| Code | Meaning | What to do |
|---|---|---|
| 0 | Everything was extracted and verified. | Nothing. |
| 1 | Finished, but something did not match or could not be read. | Read the last lines of the log and `unverified` in `manifest.json`. Fix the cause, then `ledgerferry extract --resume <folder>` or `ledgerferry reports <folder>`. |
| 2 | Invalid options, an unreadable baseline, a plan larger than `--max-requests`, an output folder that holds an unfinished run, or the run was stopped (Ctrl+C or the window's Stop). | Correct the command; for an unfinished or stopped run use `ledgerferry extract --resume <folder>` (window: **Resume a stopped run…**). |
| 3 | The read-only safety check refused a request. Nothing was read. | Please report it as a bug. |
| 4 | QuickBooks or Windows is not ready. | Run `ledgerferry check`; see [QuickBooks is not ready](#quickbooks-is-not-ready). |
| 5 | The output folder or company file path cannot be used. | Choose a **new or empty** output folder outside the company file's folder, on a local path (no `\\server\share`). If QuickBooks has a different company file open, close it. |
| 6 | `extract` could not open a session with QuickBooks. Nothing was read. | On a first run: open the company file in QuickBooks as Admin and start again, then grant the permission (see [QuickBooks cannot open the company file](#quickbooks-cannot-open-the-company-file)). Otherwise read the logs listed there. |

## QuickBooks is not ready

- **QuickBooks runs "as administrator" but LedgerFerry does not (or the other way round).** Windows does not let
  programs at different privilege levels talk to each other. Start both normally.
- **`QBCFMonitorService` is stopped.** QuickBooks needs this service to open a company file for another program.
  Open `services.msc`, find **QBCFMonitorService**, and start it (administrator rights needed). To have Windows
  restart it automatically: its **Recovery** tab → "Restart the Service" for each failure.

## QuickBooks cannot open the company file

When a run reports that QuickBooks could not open the file or could not be reached, look at these logs, in order:

1. `C:\ProgramData\Intuit\QuickBooks\qbsdklog.txt` — the SDK's own log (connection and session errors).
2. `%LOCALAPPDATA%\Intuit\QuickBooks\Log\<version>\QBWin.log` — QuickBooks' application log.
3. Windows Event Viewer → **System** (Service Control Manager: did `QBCFMonitorService` stop?) and **Application**
   (QuickBooks errors).

Common causes:

- The file is open in multi-user mode, or another user has it open. Switch to single-user mode.
- LedgerFerry was started with `--company-file` while QuickBooks is closed, but the "allow access even if QuickBooks
  is not running" permission was not granted for this company file (see the user guide).
- `qbsdklog.txt` says **"This application is not allowed to log in automatically to this QuickBooks company
  file"** (error 80042585). The unattended-access permission is missing for this program file: QuickBooks binds
  it to the executable of an unsigned program, so a moved or updated LedgerFerry needs it again. With QuickBooks closed
  no permission dialog can appear: open the company file in QuickBooks as Admin, run LedgerFerry once and grant
  access (or set it in `Edit → Preferences → Integrated Applications → Company Preferences`).
- **In QuickBooks' permission dialog the box for `yes` is greyed out.** Click the green link "Learn more about
  permissions of applications that integrates with QuickBooks" at the bottom of the dialog; the box then accepts
  text. Type `yes`, then **Continue** and **Done**.
- QuickBooks shows a dialog (an update prompt, a login box, a "file needs to be updated" message). Answer it in
  QuickBooks, then run again.
- An earlier run was killed and left an SDK session open; QuickBooks then says another application is using the
  file. Quit QuickBooks (if it will not quit, end `QBW.EXE` in Task Manager — LedgerFerry never writes to the file,
  so this is safe for the data) and start again; `--resume` continues the interrupted run.

## The run seems stuck

If QuickBooks does not answer a request for 15 minutes, LedgerFerry prints a line starting with `!! STALL` and
repeats it every 15 minutes while the request is still open. Usually QuickBooks has crashed and shows an
**Unrecoverable Error** dialog. With automatic recovery on (the default), LedgerFerry handles that dialog itself.
Otherwise: click **Don't Send** (never *Send*: it would send company data to Intuit), stop LedgerFerry, and continue
with `ledgerferry extract --resume <folder>`. Change the threshold with `--stall-seconds N` (`0` turns it off).

## QuickBooks crashed during a run

With automatic recovery (default), LedgerFerry:

1. recognises QuickBooks' crash dialog and clicks **Don't Send** (never *Send*);
2. ends the crashed QuickBooks process;
3. reopens the same company file (this needs the "even if QuickBooks is not running" permission);
4. asks for the request that crashed QuickBooks again in a smaller piece (month → week → day), never the identical
   request again.

The same applies while a run is still counting the company file at its start; if QuickBooks cannot be reopened
then, run the same command again (there is nothing to resume yet).

If the file cannot be reopened after three attempts, the run stops with a `SESSION LOST` line that says exactly what
to do. A piece that cannot be split further is asked once more on the next `--resume`, never a third time.
After a crash Windows shows a message titled "QBW.EXE - …". Windows shows these messages **one at a time**: a crash's
message waits in a queue while an earlier one is still on screen, and appears only once that one is closed. So after
clicking Don't Send, LedgerFerry first clicks OK on such a message already on screen, then on this crash's own. When
the run ends after a crash in **this** run, it clicks OK on each such message still on screen as Windows shows the
next one (at most 30), and says how many closed. A click is reported only if the message really closed; if one stays
(or more than 30 were queued), the run (and the window) asks you to click **OK** on it yourself, and clicking OK may
reveal the next one: repeat until none is left. It only closes the message, QuickBooks' data is not affected. Turn
recovery off with `--no-auto-recover` (or untick the box in the window); the run then only prints that request.
Without a crash in the run (or with only a crash during the count at the start of a run) the end of the run does not
look for such a message: click **OK** on it yourself.

## Audit Trail on the sample company

On Intuit's sample company files, QuickBooks crashes repeatedly while producing the Audit Trail report, and some
months come back empty or without the subtitle LedgerFerry uses to verify the period. The run then ends with exit
code 1 and lines such as `reports: EMPTY where the records say rows exist … AuditTrail` and `verify: FAILED … column
set was not measured to the end`. Everything else (record counts, journal, posting pass, accrual and cash trial
balances) is verified and matches. For a real migration, also export the Audit Trail by hand
([manual exports, step 2](manual-exports.md#2-audit-trail--excel)).

## Refusals in the summary

QuickBooks refuses some requests by design. LedgerFerry still sends them and records the code, so you can see that
nothing was skipped silently:

| Status | Meaning |
|---|---|
| 3250 | The feature is not enabled in this company file (for example multicurrency, advanced inventory, sales orders, units of measure). There is no data behind it. |
| 3262 | The request needs a subscription the company file does not have (typically payroll detail). |
| 3231 | The request is not available in this QuickBooks edition or setup. |
| 3151 / 3152 / 3153 | QuickBooks' report engine does not accept that option for that report type; LedgerFerry adjusts and records it. |

## Windows says the app is unrecognised

The program is not code-signed yet. Choose **More info → Run anyway**, after checking that the zip's SHA-256
(`Get-FileHash <zip>` in PowerShell) equals the value published on the release page.

## Reporting a problem

Open an issue with: the LedgerFerry version (`ledgerferry --version`), the QuickBooks product and version, the exit
code, and the last lines of the log. **Never attach the company file, the extract folder, `manifest.json` or
screenshots that show company data.** Element names, status codes and counts are enough.
