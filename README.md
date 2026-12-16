# SurePrep Binder MCP Server - V7

An MCP server for Claude Desktop that creates SurePrep binders through the **SurePrep V7 API**: CreateBinder, then one UploadBinderDocuments call per document, then SubmitBinder. It works one binder at a time, in bulk from an Excel file, or by watching a folder automatically.

**You choose the environment (STAGE or PROD) in chat at the start of every session.** Nothing is preselected. Until you choose, no SurePrep call can be made.

Folder automation can also run in a **background worker** that keeps going when Claude Desktop is closed, across several folders, each in its own environment. It can send **Teams and email notifications**.

V5 was sunset on 31 Aug 2026. This version replaces it. See `MIGRATION_V5_TO_V7.md` for what changed.

**Where the server keeps its data:** `%LOCALAPPDATA%\SurePrepBinderMCP\`, outside OneDrive. That folder holds `logs\` (logs, run history, processed-files ledgers), `locks\` and `worker\` (background jobs and status).

---

## 1. Setup on Windows (one time)

```powershell
cd "C:\BinderCreationMCPServer"
powershell -ExecutionPolicy Bypass -File scripts\setup.ps1
```

`setup.ps1` finds Python 3.11+, creates `venv`, installs the packages, creates `.env` from `.env.example`, runs the tests, creates `DocumentDropBox` and adds the server to Claude Desktop (keeping a backup of your config). Run it again after an update with `-SkipTests`. Colleagues: start with **QUICKSTART.md**.

### Logging in: a window on your screen, one login per domain

You never type a Client Secret into the chat, and you never edit files.

1. In Claude, say for example *"Use PROD, domain FirmA"*. The domain is optional.
2. If the server has no login for that **environment + domain**, a **login window opens on your screen**. It may be behind other windows; look for "SurePrep login" in the taskbar. Enter that domain's **Client ID** and **Client Secret**, from that environment's FileRoom → Admin → API → App Management.
3. Choose whether to keep the login:
   - **Leave "Remember on this computer" unticked:** the login is used for this session only and forgotten when Claude Desktop closes.
   - **Tick it:** the login is saved in Windows Credential Manager for that environment + domain, and the window won't appear again for it.
4. Every domain has its **own** login. Switching from FirmA to FirmB asks for FirmB's credentials and never reuses FirmA's.
5. **Log off:** say *"log off"*. This ends the session (environment, domain and token) so you can choose another environment or domain. The remembered login is kept unless you also say *"and forget the saved login"*. Log off is refused while a binder run is in progress; if folder automation is running, Claude asks before stopping it.
6. **Change a login:** say *"re-enter credentials"*. **Remove a login:** say *"forget the login for PROD domain FirmA"*.
7. **Background jobs** need a **remembered** login, because the worker runs without you there to answer the window.

Run history, the processed-files record and binder lookups are kept separately per environment + domain. Optionally, `scripts\store_credentials.py --env prod --domain FirmA --test` manages logins from PowerShell.

### Settings: use the `.env` file

Copy `.env.example` to `.env` in the project folder and adjust it. Both the MCP server **and the background worker** read `.env`.

The worker **cannot** see the Claude Desktop config's `env` block, so keep settings in `.env`. If the two ever run with different folders or URLs, `list_background_jobs` warns you and `add_background_job` refuses.

### Register with Claude Desktop

`setup.ps1` does this for you. To do it by hand, merge `claude_desktop_config.example.json` into `%APPDATA%\Claude\claude_desktop_config.json`, then restart Claude Desktop. Keep only one `sureprep-binder` entry: replace the old V5 one rather than running both.

### One-click install (pilot, 2.16)

A `.mcpb` file installs the server in Claude Desktop with a double-click (or by dragging it onto the window) and shows a settings form (environments, your SurePrep login email, Downloads folder, chat upload folder). Logins still go into the Windows pop-up and Credential Manager.

- Build it on a PC with the project venv: `venv\Scripts\python scripts\build_mcpb.py` -> `dist\SurePrep-Binder-Assistant-<version>.mcpb`. Packages are installed into the bundle with the venv's pip (so the usual package feed is used).
- The installing PC needs **Windows and the same Python version** (major.minor) as the PC that built it, as `python` on PATH; the manifest states it.
- Run history and settings live in `%LOCALAPPDATA%\SurePrepBinderMCP` (a one-click install reads its `.env` from there), so an extension update keeps them.
- The background worker is still installed with a command: ask Claude "how do I install the background worker?" (`get_worker_install_command`).
- On Team/Enterprise plans an admin can turn off installing extensions - check your organisation's setting first.

---

## 2. Choosing the environment

| Environment | API root | Confirmed from |
|---|---|---|
| 🟢 STAGE | `https://apistage.sureprep.com/V7` | `apistage.sureprep.com/swagger` |
| 🔴 PROD | `https://api.sureprep.com/V7` | `api.sureprep.com/swagger` |

**How a session works**

1. You open Claude Desktop and ask for anything SurePrep-related. Claude asks **"Which environment: STAGE or PROD?"** The server tells Claude to always ask first and never pick an environment itself.
2. You answer, for example "Prod env". Claude calls `select_environment`, and the server switches to that environment's address and credentials and logs in.
3. Every later call (create, upload, submit, automation) goes to that environment only. Every reply starts with the banner 🟢 STAGE or 🔴 PROD.

**Rules**

- **Nothing works until you choose.** Every SurePrep tool refuses to run and replies "ask the user which environment". Only status, history, folder, template and disable-automation work without a choice.
- **Never remembered.** The choice isn't saved, so after a Claude Desktop restart you're asked again.
- **Expires when idle.** After 30 minutes without SurePrep activity, the choice expires and you're asked again. One server process is shared by all your Claude chats, so this stops a new chat from silently continuing on Prod. While automation is running, the choice is held instead.
- **Switching** ("switch to Stage") is allowed between runs. The old token is discarded and the new environment's credentials are used. Switching is **blocked while automation or a run is in progress**: disable automation first.
- **Prod has an extra check.** Actions that create binders on Prod also need `confirm_production=true`, which Claude passes only after you confirm that specific action.
- **Limitation:** the server can force Claude to make the selection, but it can't technically prove a person typed the answer. The server instructions forbid Claude from choosing on its own, and the banner on every reply makes the environment visible.
- Each environment has separate credentials, run IDs (`STAGE-…` / `PROD-…`) and processed-files ledgers. A file processed on Stage is not blocked on Prod.
- **Differences between the two APIs are handled automatically.** Prod's GetToken returns `Token`/`TokenExpiry` while Stage's returns `token`/`tokenExpiry`. Prod's upload uses `binder_Id` while Stage's uses `binder_id`.

---

## 3. Tools

| Tool | What it does |
|---|---|
| `select_environment` | **Always first.** Sets STAGE or PROD for the session, as you named it, and logs in |
| `log_off` | Ends the session: discards the token, drops a session-only login and clears the environment + domain, so you can choose another. Keeps the remembered login unless `forget_saved_login=true`. Background jobs are not affected. |
| `authenticate` | Re-authenticates to the selected environment. Tokens also refresh automatically before they expire and once more if the API returns 401. |
| `set_folder_path` | Sets the folder that holds `Bulk Binder Creation.xlsx` and the documents |
| `validate_bulk_file` | **Dry run.** For each row it shows **NEW binder** or **ADD to binder X**, the Additive value, OCR / K-1 and the document names. Checks required fields, types, duplicates, the 9-character password limit, which documents each row will get, and documents that match no row. Sends nothing to SurePrep. |
| `create_bulk_binders` | Processes every valid row. Like automation, it then moves the Excel file and documents into `Archive\<run>\`: `Processed`, or `Failed` with a retry workbook. `Results.xlsx` goes in the same place. Nothing is deleted. To leave the files in the folder, say so in chat (`archive_files=false`) or set `SUREPREP_MANUAL_ARCHIVE=0`; the results are then written next to the Excel file. |
| `create_single_binder` | All 32 V7 CreateBinder fields, plus `IsProcessedByAdditive` and `IsInHouseProcess` |
| `add_documents_to_binder` | Adds new documents to an **existing** binder: no CreateBinder, uploads the new `{Locator_No}_*` documents, then calls SubmitBinder once. See section 3a. |
| `get_binder_status` | **Read-only.** Shows the current SurePrep status of binders (`POST /V7/Binder/GetStatus`): status name, status ID and the date it was set. Give binder IDs, a Locator_No (its latest binder in this environment + domain), or nothing for every binder of the latest run. Nothing is changed in SurePrep, and Prod needs no confirmation. |
| `get_binder_360` | **Read-only (new in 2.11).** Everything about ONE binder in one answer: details (client, owner, members, office, service, template, dates), current status and days in it, states, the latest audit-log entries, pending items for the client and tax year (uncleared notes, unreviewed items, open client requests), this tool's own history for it, and a suggested next step. Give a binder ID or a Locator_No. A section SurePrep refuses shows as "not available"; the rest still shows. Nothing is logged. |
| `get_attention_briefing` | **Read-only (2.12).** "What needs my attention today?" Sorts this tool's binders of the last N days (default 30) in the logged-in environment + domain into needs fixing, ready for review, waiting on the client, no recent activity, in progress and finished, each with a next step. Calls are spaced out (`SUREPREP_CALL_PAUSE_SECONDS`) and capped. |
| `get_missing_items` | **Read-only (2.12).** The binder's Missing Items Report and the client's open requests, so Claude can draft a follow-up email for you to review. Never sends anything; the client's email address is not stored. |
| `get_final_documents` | **Read-only (2.13).** The final documents SurePrep made for a binder (SPbinder PDF, tax return draft, TDO report, Missing Items report, DWP PDF, binder data file) with version, size, date and ID. |
| `download_final_documents` | **Read-only (2.13).** Saves a binder's final documents (newest version of each type, or `document_ids` / `all_versions`) to `Downloads\SurePrep\<ENV>-<DOMAIN>\<binder>`. Never overwrites a file and never puts the files into the chat; does not take them out of SurePrep's delivery queue. |
| `print_binder` | **Changes data (2.13).** Asks SurePrep to make a binder's final documents (`PrintBinder`). First call = preview only; it prints only with `confirm=true` after you said yes for that binder (plus `confirm_production` in Prod). Only when SurePrep's work is finished (error 1149 otherwise). Uses the domain's daily/hourly print limit, which the whole firm shares (1151/1152). |
| `open_binder` | **2.14.** Opens a binder in the SurePrep desktop app (SPbinder / SmartWorkPapers) on this PC. SurePrep makes a one-time `.pbfx` sign-in file for YOUR login (`DownloadBinderPBFX`, `Mapped_Id` = your SurePrep login email, as you give it or from `SUREPREP_USER_EMAIL` / `SUREPREP_REVIEWER_EMAIL`). The file is written to a private temp folder, opened at once and deleted 2 minutes later; it is never shown or logged. SurePrep refuses with 1111 (email not an active user of the domain), 1120 (no 7216 consent), 1110 (status does not allow it yet). |
| `bulk_update_binders` | **Changes data (2.15).** Change the status, owner, office location or project ID of up to 50 binders (typed, pasted, or an Excel file with Binder_ID / Action / New_Value). Always two steps: a preview that reads every binder and checks SurePrep's rules (current → new, warnings, skipped rows with the reason), then `run_plan_id` runs exactly that preview once, one binder at a time (plus `confirm_production` in Prod). Status: only after SurePrep's verification and only to the firm's own statuses; it can start the domain's print/delivery workflow and cannot be set back to "no firm status". Owner: the current members are sent along so nobody is dropped (SurePrep adds the old owner as a member), and the binder is re-read to report any change. Owner/office need your own SurePrep login email. Old values go to `.data/bulk_updates.jsonl`; `undo_plan_id` previews putting them back. |
| `create_rollforward_excel` | **Read-only (2.16).** Season roll-forward: a pre-filled Bulk Binder Creation Excel for the next tax year, from every binder of the source year in SurePrep (`BinderInfo/GetBinderDetails` with client ID "0") plus this tool's archived Excel files (client email, names). Picks the new year's template (same name as last year's, or the only one for that binder type + tax software), skips clients that already have a binder of that type for the target year, marks empty required cells yellow and lists what to check on a "Roll-forward review" sheet. SSNs, client passwords and trust EINs are not copied unless asked. Creates no binders. |
| `sort_documents` | **Local only (2.16).** Smart document intake: for documents in the drop folder without a `<Locator_No>_` prefix, reads each PDF's text on this PC (pypdf) and suggests the client (Excel row) - by SSN or its last 4, trust EIN, locator / client ID or name - and a new name `<Locator>_<form> - <name>` (W-2, 1099-x, 1098, K-1...). Preview first; `apply_plan_id` renames exactly that preview (never overwrites, skips files changed since); `undo_plan_id` renames back. The text is never shown, logged or sent anywhere. No OCR: scans and pictures are listed for sorting by hand. |
| `get_worker_install_command` | **2.16.** Shows the exact PowerShell command to install / restart the background worker for this installation (useful for a one-click install). |
| `launch_review_wizard` | Starts SurePrep's **Review Wizard** for one binder (`POST /V7/RWAPI2.0/LaunchReviewWizard`, with the binder ID and the reviewer's SurePrep email) and **opens it in your default browser**. Give the binder ID or a Locator_No. Claude never guesses the email: you give it, or set `SUREPREP_REVIEWER_EMAIL` in `.env`. The returned link signs you in, so it isn't shown in chat (unless you ask for it) and isn't logged. Only `https` links on `sureprep.com` are opened; add other hosts with `SUREPREP_REVIEW_HOSTS`. |
| `prepare_chat_upload` / `create_binders_from_chat` | **Binders from chat:** paste binder details (copied from Excel, up to 20 rows) and attach the documents. See section 3f. |
| `enable_automation` | Checks the folder every N minutes. The first check runs immediately. |
| `disable_automation` | Stops the automation |
| `check_automation_status` | Shows the environment, credentials, token, automation statistics and the last run |
| `get_run_history` | Lists recent runs with each binder's ID, status and error |
| `create_excel_template` | Writes a blank V7 template that includes a field-guide sheet |
| `create_domain_excel` | Writes the bulk Excel for the **logged-in environment + domain**, with drop-downs of its service types, templates and office locations read live from SurePrep. See section 3e. |
| `add_background_job` | The background worker watches a folder in the **currently selected** environment, even with Claude Desktop closed. See section 3b. |
| `list_background_jobs` | Worker health, plus each job's folder, environment, last check, runs and errors |
| `update_background_job` | `pause`, `resume` or `remove` a job. Resuming a Prod job needs `confirm_production`. |
| `export_run_history` | Excel export of run history (one row per binder) for reporting. See section 3d. |
| `watch_binder_status` | **2.12.** Status-change alerts by Teams/email for the logged-in environment + domain, run by the background worker (works with Claude Desktop closed): every 15 min (5-240) it reads the status of this tool's recent binders and sends one message listing the ones that moved. Optional `digest_time` (HH:MM) sends the attention briefing once a day; `documents=true` (2.13) also tells you when new final documents appear (checked hourly per binder; type and version only). Asking again updates the existing alerts. Read-only. Needs a remembered login and a notification channel; manage it with `list_background_jobs` / `update_background_job`. |
| `create_dashboard` | **New in 2.11.** One-page HTML dashboard in your Downloads folder, opened in the browser: new binders per day, by environment and domain, time per binder, what needed attention, latest binders, and estimated time saved when the minutes per binder by hand are known. From this PC's run history only (no SurePrep call, no login). See section 3d. |

### 3a. Adding documents to an existing binder

This follows SurePrep's documented workflow. SurePrep says: *"You don't need to call [CreateBinder] again when adding additional documents to binders with leadsheets."*

1. **No CreateBinder.** The existing binder ID is used. SurePrep keeps the original account number and service type.
2. **UploadBinderDocuments** is called for each new document.
3. **SubmitBinder** is called **once**, after all uploads, with the binder's **original `IsProcessedByAdditive`** value. SurePrep doesn't allow changing it after submission.

You can trigger it two ways:

- **Chat:** for example, "Add the new documents for APIVKK21". `add_documents_to_binder` finds the latest binder for that Locator_No in this environment's run history, or you can give a `Binder_Id`. Use `submit=false` to upload in batches and submit with the last batch. Uploaded documents move to `Archive\<run>\Processed`, so repeating the request can't upload them twice.
- **Excel / automation:** fill the **`Binder_Id`** column, plus `Locator_No`, on a row. Other columns are optional for these rows, and CreateBinder is skipped. Rows without a `Binder_Id` create new binders as before. Both kinds can be mixed in one file.

How the Additive value is decided:
- It's taken from run history when this server created or updated the binder.
- If the binder came from somewhere else, you supply it, and it must match the original.
- If it's unknown, or differs from the original, the row is refused before any call is made.

**Retries continue the same binder.** When an upload or submit fails, the retry workbook contains the row's `Binder_Id`. Documents that already reached SurePrep are archived in `Processed` and not uploaded again. After a failed submit, the retry only calls SubmitBinder.

**Not yet confirmed by SurePrep:**
- whether binders **without** leadsheets also skip CreateBinder (the documentation only covers binders with leadsheets)
- which binder statuses accept new documents

If SurePrep rejects an add, its error text is shown as-is.

### 3b. Background worker (runs without Claude Desktop)

Chat automation (`enable_automation`) stops when Claude Desktop closes. The **background worker** is a separate program that Windows Task Scheduler starts at logon, and it runs the same safe pipeline.

**Install it once** (no admin rights needed; corporate policy may block scheduled tasks):

```powershell
powershell -ExecutionPolicy Bypass -File scripts\install_worker.ps1
```

**Add folders from chat.** For example: select PROD, then "watch C:\Drops\Firm A in the background". Claude calls `add_background_job`, and the job stores the environment you selected. Each job keeps its environment even if you later select a different one in chat. You can add several folders in different environments.

**Manage jobs:** `list_background_jobs`, then `update_background_job` with pause, resume or remove.

**Stop or uninstall:** `scripts\uninstall_worker.ps1` asks the worker to finish the binders in progress first (it waits up to 15 minutes), then removes the task. Add `-StopOnly` to stop without removing it. `scripts\start_worker.bat` runs the worker in a console for troubleshooting.

**How it behaves:**
- Each folder is checked every `check_seconds` (default 60).
- Job changes are picked up within seconds, and the worker writes a heartbeat to `worker\status.json`.
- Only one worker runs per computer.
- The worker and the chat server never process the same folder at once. An operating-system lock guards each folder, and Windows releases it automatically if a process dies.
- A folder can be watched **either** by chat automation **or** by a background job, not both.

### 3c. Notifications (Teams and email)

Unattended runs (chat automation and the background worker) can notify you. Manual chat runs report in the chat.

- **Teams:** in the channel, choose **⋯ → Workflows → "Post to a channel when a webhook request is received"**, copy the URL, then run `python scripts\configure_notifications.py --teams`. The URL is stored in Credential Manager.
- **Outlook (easiest):** run `python scripts\configure_notifications.py --outlook you@firm.com`. It saves `SUREPREP_NOTIFY_OUTLOOK=1` and `SUREPREP_NOTIFY_EMAIL_TO` in `.env`, and alerts are then sent by this PC's Outlook from your own mailbox: no mail server, no password. Windows only; Outlook must be set up on the PC (if it is closed, the message waits in the Outbox until Outlook opens). Test with `--test`; turn off with `--remove-outlook`.
- **Email:** set `SUREPREP_SMTP_HOST`, `_PORT`, `_FROM`, `_USER` and `SUREPREP_NOTIFY_EMAIL_TO` in `.env`. If a password is needed, run `configure_notifications.py --smtp-password`. TLS is always verified, and a password is never sent without encryption. Port 465 uses implicit TLS.
- **Check it works:** run `python scripts\configure_notifications.py --test`.
- **What gets sent:** an alert when each run finishes (totals, environment, run ID, Results file), and **one** alert per distinct problem, not one every cycle. For example, automation stopping because of credentials. `SUREPREP_NOTIFY_ON=failures` sends only problems. Client locators are included only if `SUREPREP_NOTIFY_INCLUDE_LOCATORS=1`. Names, emails and SSNs are never sent.

### 3d. Parallel processing and reporting

- **Parallel binders:** `SUREPREP_MAX_CONCURRENCY` (default **1**, maximum 10) processes several binders of one run at the same time. Results keep the Excel row order. Raise it to 3–5 only after a Stage test, because SurePrep's rate limits aren't documented. HTTP 429 responses are retried.
- **Time taken:** every binder that reaches SurePrep is timed from its first API call (CreateBinder, or the first upload when adding documents) to its last (SubmitBinder, or the step that failed). The time appears on each line of the chat summary (`· 12.4 s`), in a **Time taken (s)** column of `Results.xlsx`, in the run history and in the export. The summary also shows the run's total time. Dry runs send nothing, so they aren't timed.
- **Dashboard (2.11):** `create_dashboard` (for example, "show this month's dashboard", "dashboard for last month on PROD", "dashboard, a binder takes 12 minutes by hand") writes `SurePrep Binder dashboard - <period> - <timestamp>.html` to Downloads and opens it. Time saved = new binders x minutes by hand - the time the tool took; it is shown only when the minutes are known, and it is labelled as an estimate.
- **Export:** `export_run_history` (for example, "export the last 30 days for PROD") writes `exports\SurePrep binder runs <ENV> <timestamp>.xlsx`, with a Binders sheet (one row per binder: status, binder ID, mode, Additive, error, time taken) and a Runs sheet (including total time).
- **Not for the analytics dashboard:** the Binder Analytics dashboard reads SurePrep's firm-wide API submission log, which already includes this server's submissions. Don't add this export to that workbook, or they'll be counted twice.

### 3e. Domain Excel with drop-downs (no Swagger needed)

Say *"give me the Bulk Binder Creation Excel for this domain"* after logging in. The server calls three **read-only** lookups with your login (`/V7/Lookup/ServiceTypes`, `/V7/Lookup/OfficeLocations`, `/V7/Lookup/BinderTemplateList`). It then saves `Bulk Binder Creation - <ENV> <DOMAIN> - template.xlsx` in your **Downloads** folder, not in the watched drop folder. An existing file is never overwritten; a `(2)` copy is written instead. Fill it in, save it as `Bulk Binder Creation.xlsx` and drop it into the drop folder with the documents. Another folder can be named in chat, or set as the default with `SUREPREP_DOWNLOAD_DIR` in `.env`. Say *"and open it"* to open it in Excel straight away.

- `service_Type_ID`, `office_Location_ID` and `template_ID` get **drop-downs of names**. Templates are labelled `<TaxSoftware>-<TaxYear>-<Name>`, for example `GoSystem Tax RS-2025-1041 - SurePrep Predefined`. Entries with an error code are left out, and duplicate labels get their ID appended, e.g. `… [41947082]`.
- A hidden `Lists` sheet holds every name with its ID. A very hidden `_SurePrepInfo` sheet records the environment + domain the file was made for.
- **When the file is validated or processed**, every name is matched (upper/lower case ignored) against a **fresh** lookup and replaced by its ID. The dry run shows `IDs: template '…' → 41947082 · office 'Irvine' → 21741`. An unknown name makes that row invalid, with suggestions. If the lookups can't be read, nothing is sent and the file stays where it is.
- **BinderTypeId** is filled from a template picked by name when the row leaves it blank.
- **Wrong-domain guard:** a file made for one environment + domain is refused while another is selected, and is left where it is.
- **Nothing changes for numeric files:** a file with numeric IDs only makes no name lookup and is processed exactly as before. The retry workbook stores the resolved IDs.
- **Domain checks (2.11):** if the domain's custom field is turned on, the `custom_Field` header is red (required) with a note naming the field, and the "How to use" sheet lists the domain's settings. The same checks run on every dry run and run with new binders, for numeric files too: an empty custom field (error 1094) and service types 3 / 5 without 7216 consent (error 1339) are flagged before anything is sent; a row asking for Additive in a domain with Additive off gets a warning.

### 3f. Binders from chat (paste details + attach documents)

1. While logged in, paste the header row and binder row(s) **copied from Excel**, or one `field: value` per line, attach the documents, and say *"create this binder"*.
2. Claude calls `prepare_chat_upload`, which creates `ChatUploads\<timestamp-locator>\`. This folder is separate from the drop box, so automation never sees it; change it with `SUREPREP_CHAT_UPLOAD_DIR`. Claude then saves the attachments into it. The first time, you approve Claude's access to that folder. If the chat can't save files to your PC, Claude asks you to copy the documents in (`open_folder` opens it).
3. `create_binders_from_chat` writes the pasted rows to a request workbook in that folder and runs the **same pipeline as a bulk run**:
   - names are turned into IDs and BinderTypeId comes from the template;
   - the preview (dry run) comes first, and nothing is sent until you say *go*;
   - Prod needs explicit confirmation;
   - afterwards, the folder's files move to `Archive\<run>` with `Results.xlsx`, and each binder's time taken is recorded in the run history.
4. **One binder:** every document in the folder belongs to it, and `{locator_No}_` is added to file names that don't have it. **Several binders:** documents must be named `{locator_No}_…`.
5. **Duplicate protection:** the same details plus the same documents in the same environment and domain can't create binders twice.
6. **Why documents go through a folder:** a tool call can only carry text. Copying the original file to your PC keeps it byte-for-byte identical; it's never re-typed.
7. **Real client documents:** attaching them sends them, with SSNs, through Claude. The drop box keeps documents on your PC, so prefer it for real clients unless company policy allows otherwise.

### Documents

Name the files `{Locator_No}_anything.ext` and put them in the watched folder. Accepted types are `.pdf .xls .xlsx .xlsm .docx .xml`. Matching ignores upper/lower case.

---

## 4. Safety rules

- **Nothing is deleted.** Automated runs move each file to one of these places:
  ```
  <folder>\Archive\<run-id>\
      Bulk Binder Creation.xlsx       (the input)
      Results.xlsx                    (status, binder ID and error per row)
      Processed\                      (documents of submitted binders)
      Failed\                         (documents of failed rows)
      Failed\Retry - Bulk Binder Creation.xlsx   (only the failed rows: fix them and drop back)
  ```
  Documents that match no row are left where they are, and the run lists them.
- **The Excel file is claimed first.** Automation moves the Excel into `Archive\<run>\` *before* the first API call, so even a crash mid-run can't make the same rows run again. If a document can't be moved because it's open in Acrobat, the run notes it and leaves the file in the folder. Results and history are always written.
- **The same Excel file is never processed twice by accident.** Every processed file's fingerprint (SHA-256) is kept in `%LOCALAPPDATA%\SurePrepBinderMCP\logs\processed_files_<env>.json`. Automation skips a file it has already seen, and `create_bulk_binders` refuses one unless you pass `allow_reprocess=true`. So a manual run followed by automation on the same folder won't submit everything twice.
- **A binder is submitted only if every one of its documents uploaded.** If an upload fails, the binder is created but not submitted. Its ID is reported so you can finish or remove it in FileRoom before retrying.
- **One client's documents can't land in another client's binder.** If one file matches two different locators (for example `ABC_1_W2.pdf` matches both `ABC` and `ABC_1`), both rows are blocked until the file is renamed. Duplicate locators and identifiers are detected regardless of upper/lower case.
- **No empty binders.** A row with no documents (or an empty file) is never created, unless `LinkBinder=1`, in which case TaxCaddy supplies the documents.
- **No duplicates from retries.** Only failures where the request provably never reached SurePrep are retried: connection refused, connect timeout, 429 or 503. A timeout *after* sending, or a 500/502/504, is reported as **UNKNOWN: check FileRoom** and never retried. If SurePrep becomes unreachable mid-run, the remaining rows are marked NOT_PROCESSED and go to the retry workbook.
- **Real error text.** Errors show SurePrep's own `ErrorCode` and `ErrorDesc`. A hint is added for codes seen before (1000, 1048, 1059, 1089, 1125).
- **Automation is careful about when it runs.** Before touching anything, it waits until no file in the folder is still changing (sizes and timestamps compared across 30 seconds), checks that the Excel isn't open (`~$` lock file), and requests a fresh token. A file that can't be read is left in place. Wrong credentials stop automation after 3 failures in a row, while network blips only postpone it.
- **Stopping is safe.** `disable_automation`, or closing Claude Desktop, lets the current binders finish. A run still waiting to start is cancelled. If Claude cancels a manual tool call, the run still completes and writes its results. If a binder is interrupted anyway, it's recorded as UNKNOWN **with its binder ID**, so the retry continues it instead of creating a duplicate.
- **Production is detected from the host name.** Any API host that isn't clearly a test host counts as production and needs `confirm_production=true`.
- **Secrets stay out of files.** Credentials live in Credential Manager. Tokens, secrets, webhook URLs and SSNs are masked in `sureprep_mcp_v7.log` / `worker.log` and in error text. Run history (`run_history.jsonl`) holds no names, emails or SSNs. All of these are under `%LOCALAPPDATA%\SurePrepBinderMCP\logs`.

---

## 5. Configuration

Settings come from `.env` in the project folder, which both the server and the worker read. Variables in the Claude Desktop `env` block reach only the server. `.env.example` lists all of them. The main ones:

| Variable | Default | |
|---|---|---|
| `SUREPREP_ALLOWED_ENVS` | `stage,prod` | Which environments this computer offers. For example, `stage` on a test PC hides Prod entirely. |
| `SUREPREP_ENV_IDLE_MINUTES` | `30` | Minutes of inactivity before the environment choice expires |
| `SUREPREP_URL_STAGE` / `SUREPREP_URL_PROD` | not set | Override an environment's API root, normally not needed |
| `SUREPREP_7216_CONSENT` | `1` | Is7216ConsentReceived sent with **every** new binder (SurePrep requires it), so it is **not** an Excel column. If an old Excel row says `0`, that row is refused rather than sent with 1. `excel` = read it from each row instead. |
| `SUREPREP_UPLOAD_IS_OCR` / `SUREPREP_UPLOAD_IS_K1` | `1` / `0` | Default upload flags. Most domains refuse SubmitBinder without at least one OCR document (error 1107). They can be overridden per run with the `isOCR` / `isK1Document` tool options, or per Excel row with the `isOCR` / `isK1Document` columns. |
| `SUREPREP_REQUIRED_FIELDS[_<ENV>[_<DOMAIN>]]` | not set | Extra fields a domain requires, for example `SUREPREP_REQUIRED_FIELDS_STAGE_ADDITIVE_01=custom_Field`. The dry run checks them before anything is sent. Since 2.11 the custom field is usually detected automatically (see `SUREPREP_DOMAIN_RULES`). |
| `SUREPREP_DOMAIN_RULES` | `on` | **2.11.** Before a run with new binders, read the domain's custom field, 7216 consent and Additive settings from SurePrep (read-only, cached 30 min) and flag rows SurePrep would reject (errors 1094, 1339). `off` turns it off. |
| `SUREPREP_CALL_PAUSE_SECONDS` | `0.25` | **2.12.** Pause between SurePrep calls when many binders are checked (attention briefing, status alerts). SurePrep's rate limits are not published. |
| `SUREPREP_MANUAL_MINUTES_PER_BINDER` | not set | **2.11.** Minutes one binder takes by hand in FileRoom. Used only for the dashboard's "estimated time saved". |
| `SUREPREP_MAX_CONCURRENCY` | `1` | Binders processed in parallel within one run (maximum 10) |
| `SUREPREP_WORKER_CHECK_SECONDS` | `60` | Default check interval for new background jobs (minimum 15) |
| `SUREPREP_NOTIFY_ON` | `all` | `all`, `failures` or `off` |
| `SUREPREP_NOTIFY_EMAIL_TO`, `SUREPREP_SMTP_*` | not set | Email notifications (see 3c) |
| `SUREPREP_USER_EMAIL` | not set | Your SurePrep login email for `open_binder` (falls back to `SUREPREP_REVIEWER_EMAIL`) |
| `SUREPREP_NOTIFY_OUTLOOK` | off | `1` = send notifications to `SUREPREP_NOTIFY_EMAIL_TO` through this PC's Outlook (see 3c) |
| `SUREPREP_DATA_DIR` | `%LOCALAPPDATA%\SurePrepBinderMCP` | Where logs, locks and worker files live. If you change it, also change the two worker scripts. |
| `SUREPREP_ADDITIVE_DEFAULT` | `0` | `IsProcessedByAdditive` for SubmitBinder. An Excel column with the same name overrides it per row. |
| `SUREPREP_UPLOAD_IS_BOOKMARK_ONLY` | `0` | UploadBinderDocuments `isBookmarkOnly` flag |
| `SUREPREP_CA_BUNDLE` | not set | Path to a `.pem` file of trusted root certificates. Normally not needed: the server already trusts the Windows certificate store, which covers corporate TLS inspection. |
| `SUREPREP_SOURCE`, `SUREPREP_DOMAIN_ID` | not set | Optional `Source` and `x-sp-domain-id` headers |

---

## 6. Development

```powershell
pip install -r requirements-dev.txt
python -m pytest
```

The tests replace the SurePrep API with a fake that records every request. They cover parallel runs, cross-process locks (including a lock held by a process that is then killed), the background worker with two jobs in different environments, notifications (Teams payload, SMTP TLS rules, de-duplication), interruption and cancellation that keep the binder ID, the request format for Stage and Prod, error parsing (JSON and XML), retries, re-authentication, environment selection (the gate, switching, idle expiry, per-environment credentials and ledgers), archiving, the no-submit-after-failed-upload rule, and automation behaviour when authentication fails.

## Project layout

```
src/
  mcp_server.py           MCP tools, server instructions, logging (with masking)
  sureprep_client.py      V7 API client
  processor.py            Shared pipeline: validate, create or add-to-existing, upload, submit, archive, report
  automation_scheduler.py Folder watcher
  binder_fields.py        V7 field list and V5-to-V7 column mapping
  excel_io.py             Excel read and write (openpyxl)
  file_handler.py         Document matching, file-name cleaning, safe moves
  credentials.py          Credential Manager and environment-variable lookup (per environment + domain)
  credential_prompt.py    Login window
  tls.py                  Windows certificate store for HTTPS
  lookups.py              Domain lists (Lookup API) and name-to-ID matching for the bulk Excel
  config.py               Environment profiles (Stage/Prod), settings, data folder
  worker.py               Background worker (Task Scheduler), one runner per job
  jobs.py                 Background job store, status heartbeat, stop request
  notifier.py             Teams (Workflows webhook) and email notifications
  file_lock.py            Operating-system locks shared by the server and the worker
  logging_setup.py        Logging with masking (server and worker)
  environment.py          Per-session environment selection, gate and idle expiry
  error_codes.py          SurePrep error hints
  domain_rules.py         Automatic domain checks: custom field, 7216 consent, Additive (Lookup V7, cached)
  binder360.py            Binder 360: one read-only answer from details, status, audit log, pending items, history
  dashboard.py            Team dashboard (self-contained HTML) from run history
  briefing.py             Attention briefing: recent binders sorted by next step (status, audit log, pending items)
  status_watch.py         Status-change alerts and morning digest (background worker job kind "status_watch")
  missing_items.py        Missing Items Report + open client requests for the follow-up draft
  final_documents.py      Final documents: list, download (read-only), print (confirmed), new-document alerts
  open_binder.py          Open a binder in the SurePrep desktop app (one-time .pbfx, private temp folder, deleted)
  bulk_update.py          Bulk status / owner / office / project ID changes: preview, run, journal, undo
  roll_forward.py         Season roll-forward Excel (SurePrep list + archived Excel files)
  smart_intake.py         Local-only document sorting (PDF text on this PC -> client suggestions)
scripts/setup.ps1          One-step install / update
scripts/store_credentials.py
scripts/configure_notifications.py
scripts/install_worker.ps1, uninstall_worker.ps1, start_worker.bat
scripts/build_mcpb.py      One-click install file (.mcpb) for Claude Desktop - pilot
packaging/manifest.template.json
templates/Bulk Binder Creation - V7 template.xlsx, Bulk Binder Creation - SAMPLE.xlsx
```
