# Changelog

## 2.16.0-v7 (Phase 4: season roll-forward, local document sorting, one-click install pilot)
- **Season roll-forward** (`create_rollforward_excel`, read-only): "roll forward 2025 to 2026" writes a pre-filled Bulk Binder Creation Excel for the new tax year of the logged-in domain. Source: every binder of 2025 in SurePrep (500 per page, also binders made in FileRoom) plus this tool's archived Excel files, which add what SurePrep does not return - above all the client email CreateBinder requires. The 2026 template is picked by last year's template name (or the only one for that binder type and tax software); clients that already have a 2026 binder of that type are skipped; older duplicates are left out. Empty required cells are yellow and a "Roll-forward review" sheet says per row what to check. SSNs, client passwords and trust EINs are not copied unless asked. No binder is created - the file goes through the usual dry run.
- **Smart document intake, local only** (`sort_documents`): documents in the drop folder without a `<Locator>_` prefix are matched to the rows of the bulk Excel by reading the PDF's text on this PC (SSN or its last 4, trust EIN, locator / client ID, names) and get a suggested name `<Locator>_<form> - <name>` (W-2, 1099-x, 1098, K-1...). A suggestion needs one clear winner; otherwise it says "not sure" with the two closest locators. Scans and pictures (no text, no OCR) are listed for sorting by hand. Nothing is renamed before you confirm the preview, nothing is overwritten, a file changed since the preview is skipped, and "undo document sorting <id>" renames back. The document text is never shown, logged or sent anywhere. Needs the `pypdf` package (`venv\Scripts\pip install -r requirements.txt`).
- **One-click install, pilot** (`scripts\build_mcpb.py`): builds `dist\SurePrep-Binder-Assistant-<version>.mcpb`, which Claude Desktop installs with a double-click and a settings form (environments, your SurePrep login email, Downloads folder, chat upload folder). Logins stay in the pop-up and Credential Manager. The installing PC needs Windows and the same Python version as the build PC. A one-click install reads its settings from `%LOCALAPPDATA%\SurePrepBinderMCP\.env`; `get_worker_install_command` shows how to install the background worker for it. The existing folder install works exactly as before.
- Everything that existed in 2.15.1 works as before.

## 2.15.1-v7 (bulk updates: wording from the first live test)
- The project ID change is labelled "project ID (custom field)" - SurePrep shows the same value as the binder's custom field - and "custom field" is understood as the change name.
- A status change on a domain without statuses of its own now says exactly that; a status list SurePrep could not send is reported separately.

## 2.15.0-v7 (Phase 3, part 3: bulk updates)
- **Change status, owner, office location or project ID of up to 50 binders** (typed, pasted, or an Excel file with Binder_ID, Action, New_Value) with `bulk_update_binders`. It always previews first: every binder is read, each change is checked against SurePrep's own rules and shown as current → new with warnings; rows that cannot work are listed with the reason. Only after you say yes is that exact preview run, once, one binder at a time (Prod also needs its confirmation). A preview is valid for 30 minutes and only in the environment + domain it was made in.
- **Status** (`ChangeBinderStatus`): only after SurePrep's verification and only to your firm's own statuses. The preview warns that SurePrep may start the domain's print/delivery workflow, and that a binder cannot be set back to "no firm status".
- **Owner** (`UpdateOwnerMember`): SurePrep replaces the member list on an owner change, so the binder's current members are always sent along (the new owner is left out; SurePrep adds the old owner as a member). The binder is read again afterwards and any member SurePrep dropped is reported.
- **Office location** (`UpdateOwnerMember`) and **project ID** (`UpdateProjectID`, overwritten; client ID, binder type and tax year come from the binder). Owner and office changes need your own SurePrep login email (`login_email`, or `SUREPREP_USER_EMAIL`), never guessed.
- **Undo:** old values are saved in `.data/bulk_updates.jsonl`. "Undo bulk update <id>" previews putting them back where SurePrep allows it.
- Status 0 is now shown as "Completed by SurePrep - no firm status set yet" (SurePrep's own status list calls it "Completed"). DreamWorkpapers PDFs get a readable name in the final documents list.
- Everything that existed in 2.14.1 works as before.

## 2.14.1-v7 (final documents: fixes from the first live test)
- A binder without final documents now shows "no final documents yet" (SurePrep answers that as error 1329) instead of an error - also in the new-document alerts.
- Versions show as v1 / v2 (SurePrep sends "V1"), and the newest version is picked correctly.
- The list no longer shows SurePrep's size field (it has no stated unit); the real size is shown for each file saved.
- Error 1331 on download is explained: SurePrep only hands out the latest version of a document (or the file is no longer stored).

## 2.14.0-v7 (Phase 3, part 2: open a binder from the chat)
- **"Open binder 730797"** opens the binder in the SurePrep desktop app (SPbinder / SmartWorkPapers) on your PC. SurePrep makes a one-time sign-in file for your own SurePrep login (`DownloadBinderPBFX`; give your login email, or set `SUREPREP_USER_EMAIL`, else `SUREPREP_REVIEWER_EMAIL` is used). The file is written to a private temp folder of your Windows user, opened right away and deleted 2 minutes later - it is never shown in the chat or written to the logs. If SurePrep refuses, the reason is explained (1111 email not an active user of the domain, 1120 no 7216 consent, 1110 status does not allow it yet, 1147 deleted). The email is never guessed.
- The Lacerte-only `GetPBFx` call is deliberately not used: its file carries the API access token.
- Everything that existed in 2.13.0 works as before.

## 2.13.0-v7 (Phase 3, part 1: final documents delivered)
- **See and save a binder's final documents.** Ask "show the final documents for binder 730797" for the files SurePrep made (SPbinder PDF, tax return draft, TDO report, Missing Items report, DWP PDF, binder data file) with version, size and date (`GetDocuments`, read-only). "Download the final documents for binder 730797" saves the newest version of each to `Downloads\SurePrep\<ENV>-<DOMAIN>\<binder>` (`DownloadDocument`, read-only: the documents stay in SurePrep's delivery queue). Files are never overwritten and never put into the chat.
- **Print a binder (with confirmation).** "Print binder 730797" first shows a preview: the binder's status, the documents it already has, and that printing uses the domain's daily/hourly print limit shared by the whole firm. SurePrep is asked to print (`PrintBinder`) only after you say yes, plus the Prod confirmation in Prod. It is refused before sending when SurePrep's work on the binder is not finished.
- **New-document alerts.** `watch_binder_status` with `documents=true` also sends one message when new final documents appear (checked at most hourly per binder; the message names the document type and version only, never file names, which can contain client names). Asking `watch_binder_status` again now updates the existing alerts instead of refusing.
- Everything that existed in 2.12.2 works as before.

## 2.12.2-v7 (Outlook notifications)
- **Alerts by email through your own Outlook.** Run `python scripts\configure_notifications.py --outlook you@firm.com` once: status alerts, digests and run notifications are then sent by this PC's Outlook to that address, with no mail server and no password. The subject and text are handed to Outlook as data only (never as part of a command), and contain binder IDs and statuses only - no names, emails or SSNs. Off unless you turn it on; Teams and SMTP email work as before. `--test` sends a test message, `--remove-outlook` turns it off.

## 2.12.1-v7 (status names fix)
- **Binders that showed status "?" now show "Verified by SurePrep - no firm status set yet".** SurePrep answers `GetStatus` with status 0 and no name when verification is finished and the firm has not set a status of its own (`API.Proc_GetBinderStatus`). The attention briefing lists these binders under **Ready for review** (with the Review Wizard as next step) instead of "no recent activity", Binder 360 suggests opening the Review Wizard, and status alerts no longer call them finished. Any other status without a name shows as "status N (SurePrep sent no name)".
- `get_binder_status` and Binder 360 no longer show "since …" / "SurePrep last updated …": the date SurePrep returns is the time it answered (GETDATE()), not when the status changed.

## 2.12.0-v7 (Phase 2: daily assistant, all read-only)
- **Attention briefing.** Ask "what needs my attention today?" to check the binders this tool made in the logged-in environment + domain (last 30 days by default; `days`, `max_binders`) and sort them: needs fixing (failed rows, failed submits), ready for review, waiting on the client (open requests), no recent activity (newest audit entry 5+ days old), in progress, finished. Each line ends with the next step. SurePrep calls are made one at a time with a short pause (`SUREPREP_CALL_PAUSE_SECONDS`, default 0.25) and capped (40 binders, deep checks for 25).
- **Status-change alerts and morning digest.** Say "tell me when my binders change status" (`watch_binder_status`): a new kind of background-worker job checks the status of this tool's recent binders every 15 minutes (5-240) and sends ONE Teams/email message listing those that moved, with the next step. The first check only records where each binder stands. Add `digest_time` (e.g. 08:30) for the attention briefing once a day. Needs a remembered login and a notification channel. Pause, resume or remove it like any background job (no Prod confirmation: nothing is changed). Locators appear only with `SUREPREP_NOTIFY_INCLUDE_LOCATORS=1`; no names, emails or SSNs.
- **Missing-items chaser.** Ask "what's missing for binder 730585?" or "draft the follow-up for binder 730585": the server reads the binder's Missing Items Report (`MIReport/GetReport`; error 1138 = not generated yet) and the client's open requests, and Claude drafts a short email listing exactly those items for you to review. The client's email address is not stored, so you give it. Nothing is ever sent automatically.
- The background worker now reports version 2.12.0. Everything that existed in 2.11.0 works as before.

## 2.11.0-v7 (Phase 1: quick wins, all read-only)
- **Automatic domain checks.** Before a dry run or a run with new binders, the server asks SurePrep what the logged-in domain requires (`Lookup/CustomFieldEnabled`, `Lookup/7216ConsentEnabled`, `Lookup/AdminSettings`, read-only, cached for 30 minutes per environment + domain). The preview then flags rows SurePrep would reject: an empty `custom_Field` when the domain's custom field is on (error 1094), and service types 3 (SCANverify 1040) and 5 (Outsource Offshore) when 7216 consent is off (error 1339). A row asking for Additive when the domain has Additive off gets a warning. The domain Excel marks `custom_Field` red (required) when the custom field is on. Rows that only add documents are never checked, and if SurePrep does not answer, nothing is blocked. `SUREPREP_REQUIRED_FIELDS` still works. Turn it off with `SUREPREP_DOMAIN_RULES=off`.
- **Binder 360.** Say "tell me everything about binder 49775383" (or give a Locator_No) for one answer: details (client, owner, members, office, service, template, dates), current status and days in it, states, the latest audit-log entries, pending items for the client and tax year (uncleared notes, unreviewed items, open client requests), this tool's own history for the binder, and a suggested next step. Read-only (`GetBinderDetails`, `GetStatus`, `GetBindersStatusWithStates`, `GetBinderAuditLog`, `GetBinderPendingItems`). A section SurePrep refuses is shown as "not available" and the rest still shows. Answers stay in the chat and are never logged.
- **Team dashboard.** Say "show this month's dashboard" for a one-page HTML file in your Downloads folder (opened in the browser): new binders per day, by environment and domain, time per binder, what needed attention, and the latest binders. From this PC's run history only, so no SurePrep call and no login needed. **Time saved** is shown as an estimate only when you say how long one binder takes by hand, or set `SUREPREP_MANUAL_MINUTES_PER_BINDER`. Locators are left out unless asked for.
- Binder 360 shows SurePrep's status date as "last updated" (it is refreshed by SurePrep, so it cannot tell how long a binder has been in a status). The "stuck" hint uses the newest audit-log entry instead: "No recorded activity for N days".
- The automated tests now ignore your own `.env`, so they pass whatever is configured on your PC (before, a setting such as `SUREPREP_UPLOAD_IS_K1=1` made two tests fail).
- Everything that existed in 2.10.0 works as before. The only change to existing behaviour: a dry run of a file with new binders now makes the three domain-check lookups (once per 30 minutes).

## 2.10.0-v7
- **Binders from chat.** Paste binder details (copied from Excel, up to 20 rows, or `field: value` lines), attach the documents and say "create this binder". Claude saves the documents in `ChatUploads\<run>` (separate from the drop box), previews (names turned into IDs, the dry run) and creates after "go". It uses the same pipeline as bulk runs: Prod confirmation, duplicate protection, archive, Results.xlsx, time taken. For a single binder, the locator prefix is added to file names automatically.

## 2.9.0-v7
- **Review Wizard.** Say "open the review wizard for binder 49775383" (by binder ID or Locator_No, with your SurePrep email) to have it open in your browser (`/V7/RWAPI2.0/LaunchReviewWizard`). The sign-in link is not shown in chat or written to the logs, and only `https` links on sureprep.com are opened. Optional settings: `SUREPREP_REVIEWER_EMAIL`, `SUREPREP_REVIEW_HOSTS`.

## 2.8.0-v7
- **Binder status.** Ask "what's the status of my binders?" to read each binder's current SurePrep status (`/V7/Binder/GetStatus`): status, status ID and date. Works by binder ID, by Locator_No, or for the whole latest run. The call is read-only.

## 2.7.0-v7
- **Time taken per binder.** Each binder sent to SurePrep is timed from its first API call to its last. The time is shown in the chat summary (`· 12.4 s`, plus the run's total), in a new **Time taken (s)** column of `Results.xlsx`, in the run history and in the export. Existing columns are unchanged.

## 2.6.2-v7
- **Runs started in chat now archive their files, like automatic pick-up.** The Excel file and documents move to `Archive\<run>\Processed` (or `Failed`, with a retry workbook) with `Results.xlsx`, so the same documents can't be sent twice by mistake. Nothing is deleted. Say "leave the files in place", or set `SUREPREP_MANUAL_ARCHIVE=0`, to keep the old behaviour.

## 2.6.1-v7
- **The domain Excel now goes to your Downloads folder**, not the drop folder. Fill it in, then drop it, named `Bulk Binder Creation.xlsx`, into the drop folder with the documents. Optional: `SUREPREP_DOWNLOAD_DIR` in `.env`, or ask Claude to open the file in Excel.

## 2.6.0-v7
- **Domain Excel with drop-downs.** Say "give me the Bulk Binder Creation Excel for this domain". The server reads the domain's service types, office locations and binder templates from SurePrep and writes a workbook where those three columns are drop-downs of names; templates are shown as `<TaxSoftware>-<TaxYear>-<Name>`. You no longer need Swagger to find IDs.
- **Names become IDs automatically** at the dry run and at processing time, using a fresh lookup. The dry run shows each name with its ID, and unknown names are reported with suggestions.
- **BinderTypeId is filled from the chosen template** when left blank.
- **Wrong-domain guard.** A domain file is refused while you are logged in to another environment or domain.
- **No change for numeric IDs.** Existing files make no lookup call and behave exactly as before.

## 2.5.0-v7
- **Log off command.** Say "log off" to end the session (environment, domain and token) and choose another environment or domain. The remembered login is kept unless you ask to forget it. Log off is refused while a run is in progress, and asks before stopping folder automation.

## 2.4.0-v7
- **Login window** for each environment and domain, with an optional "Remember on this computer" setting (Windows Credential Manager). No more editing files to change credentials.
- **7216 consent** comes from configuration (`SUREPREP_7216_CONSENT`, default `1`) and is no longer an Excel column.
- **OCR on by default** (`SUREPREP_UPLOAD_IS_OCR=1`), which avoids SurePrep error 1107 at submit.
- **Clearer dry run.** Each row shows NEW binder or ADD to binder X, Additive, OCR/K-1, and the document names.
- **Per-domain required fields** (`SUREPREP_REQUIRED_FIELDS_<ENV>_<DOMAIN>`), checked before anything is sent.
- **OCR and K-1 settings per row or per run**: `isOCR` / `isK1Document` Excel columns or tool options.
- **Hints** for SurePrep errors 1094 (custom field) and 1107 (OCR).
- **Easier drop-folder handling.** Results and retry workbooks are no longer reported as unmatched files, and a missing Excel file lists the Excel files that are present.
- **Corporate TLS inspection** is handled through the Windows certificate store (`truststore`).
- **One-step install**: `scripts\setup.ps1`, plus `QUICKSTART.md` for new users.

## 2.3.0-v7
- Background worker (Windows Task Scheduler), multiple folder jobs, Teams and email notifications, parallel binders, run-history export.

## 2.2.0-v7
- Adding documents to existing binders (Binder_Id), Additive chosen per binder, Stage/Prod selection every session.

## 2.0.0-v7
- Migration from the SurePrep V5 API to V7, with the safety changes (no duplicate binders, no submit after a failed upload, files kept and archived).
