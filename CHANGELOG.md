# Changelog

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
