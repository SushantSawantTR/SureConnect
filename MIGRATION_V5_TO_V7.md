# V5 → V7 migration notes

Sources: the SurePrep API Version 7 changelog, the "Getting started with SurePrep API" help page, the V7 Swagger screenshots (GetToken, CreateBinder, UploadBinderDocuments, SubmitBinder) and the Developer Portal tutorials (Create a new binder, Upload a document to a binder, Submitting a binder).

## API changes

| | V5 (old server) | V7 (this server) |
|---|---|---|
| Base URL | `https://api.sureprep.com/V5.0` | Stage `https://apistage.sureprep.com/V7`; Prod `https://api.sureprep.com/V7` (both confirmed from their Swagger pages), **chosen in chat each session** |
| GetToken request | `{userName, password, apiKey}` | `{"ClientID", "ClientSecret"}` (JSON) |
| GetToken response | `Token`, `TokenExpiry` | Prod: `Token`, `TokenExpiry`; Stage: `token`, `tokenExpiry` (ISO time, UTC; both handled) |
| Auth header | `authToken: <token>` | `Authorization: Bearer <token>` |
| CreateBinder request | form fields (`service_Type_ID`, …) | JSON body (`Service_Type_Id`, `SpouseFirstName`, …) |
| CreateBinder response | plain-text ID | int32 binder ID; 400 returns `{BinderID, ErrorCode, ErrorDesc}` |
| Upload | lower-case `binder/uploadbinderdocuments`; `binder_Id` plus 3 flags; PDF only | `Binder/UploadBinderDocuments`; `binder_Id` (Prod) / `binder_id` (Stage), int, plus `isK1Document`, `isBookmarkOnly`, `isOCR`, `documentType`, `submissionSource`, `isTaxSoftwareFile`; multipart `file`; .pdf .xls .xlsx .docx .xml .xlsm |
| SubmitBinder request | form `binder_ID` | JSON `{Binder_Id, IsProcessedByAdditive, IsInHouseProcess}` |
| Errors | JSON | JSON, or XML `<SurePrep.API.ErrorLogger.SPError>` (both parsed) |
| Optional headers | none | `Source`, `ApiKey`, `x-sp-domain-id`, `x-additive-jobid` |

## Field changes (CreateBinder)

- **New:** `BinderTypeId` (int) and `ExpediteProcessing` (true/false). Both are optional columns.
- **Removed:** `phone` and `extension` are not in the V7 model. They're ignored, with a warning.
- **Changed type:** `AssignMember` is now a list. In Excel, separate several members with `;`.
- **Integer fields:** `LinkBinder`, `Has_Leadsheet`, `RestrictOfficeLocation`, `IsSCANverifyPlus`, `SubmissionType`, `Is7216ConsentReceived`.
- **Existing Excel files still work.** The V5 column names are mapped to the V7 keys automatically. For example, `service_Type_ID` becomes `Service_Type_Id`, and `spouse_First_Name` becomes `SpouseFirstName`.

## Server behaviour changes (Phase 1 fixes)

| V5 behaviour | V7 server |
|---|---|
| Deleted **every** file in the folder after each run | Moves files into `Archive\<run>\Processed` or `Failed`, and never deletes |
| Submitted a binder even after an upload failed | Submits only when every upload succeeded |
| Showed guessed error messages ("Invalid credentials" for a password-length error) | Shows SurePrep's own ErrorCode and ErrorDesc, plus a hint |
| Password and API key in plain text in `automation_config.json` | Client ID and Secret in Windows Credential Manager |
| Logged full GetToken responses, including the token | Tokens, secrets and SSNs are masked |
| Excel parsed with pandas (`1.0` / `152586.0` problems) | Parsed with openpyxl, which keeps whole numbers whole |
| An unreadable or locked Excel file was deleted | Left in place and retried on the next check |
| Created binders for rows without documents | Skips them (unless `LinkBinder=1`) |
| No results record | `Results.xlsx` per run, a retry workbook, `run_history.jsonl`, and the `get_run_history` tool |
| No retries | Retries only when the request never reached SurePrep (connect errors, 429, 503); one re-authentication on 401. Timeouts and 5xx after sending are reported as UNKNOWN, never retried, so no duplicate binders |
| Same Excel could be processed again | Fingerprint ledger; the Excel is claimed into the archive before the first API call |
| Prefix matching could give one client another's documents | A file matching two locators blocks both rows |
| Pointed at Production, hard-coded | The user chooses STAGE or PROD in chat every session; nothing works until then. Prod actions that create binders also need `confirm_production=true` |

## Assumptions to verify on the first Stage test

1. **Bearer prefix.** The changelog says "Bearer"; the Swagger page only says "access token". If Stage rejects it, set `SUREPREP_AUTH_SCHEME=` (empty) to send the bare token.
2. **Production URL.** Confirmed: `https://api.sureprep.com/V7` (from `api.sureprep.com/swagger`).
3. **Token lifetime.** Taken from `tokenExpiry`. If that field is missing, the server assumes 55 minutes.
4. **Upload success body.** `[{name, message, size}]` with HTTP 200 is treated as success unless the body carries a non-zero ErrorCode.
5. **Optional headers.** `Source` and `x-sp-domain-id` aren't sent unless configured, and `ApiKey` is never sent (deprecated in V7). Ask SurePrep whether your domain needs any of them.

## Cut-over checklist

- [ ] Create a V7 application in **Stage** FileRoom, run `store_credentials.py --env stage --test`, and get a token.
- [ ] Replace the V5 entry in `claude_desktop_config.json` with this server, then restart Claude Desktop.
- [ ] Run `validate_bulk_file` on a 1–2 row Excel file with blank test PDFs.
- [ ] Run `create_bulk_binders` on Stage, then check the binders in Stage FileRoom.
- [ ] Rotate the V5 password and API key that were stored in `automation_config.json`, then delete that file.
- [ ] Create a Production app in Prod FileRoom and run `store_credentials.py --env prod --test`. Then answer "PROD" when Claude asks for the environment.

## Session environment selection (v2.1)

- The `SUREPREP_ENV` and `SUREPREP_BASE_URL` settings were removed and are ignored if present. Claude asks for the environment at the start of each session and calls `select_environment`.
- Every SurePrep tool is blocked until an environment is selected. The selection expires after 30 minutes idle, is never saved, and can't change while automation or a run is active.
- Credentials are per environment: Credential Manager entries `sureprep-binder-mcp-stage` / `-prod`, or the environment variables `SUREPREP_CLIENT_ID_STAGE` / `_PROD`.
- `SUREPREP_AUTOSTART` was removed. Automation never resumes after a restart, because the environment must be chosen first.
- Dev is not offered yet. Adding it later means one more profile in `config.py`.

## Adding documents to existing binders (v2.2)

This follows SurePrep's documented workflow ([Binder use cases](https://www.thomsonreuters.com/en-us/help/sureprep/api/sureprep-api-binder-use-cases); [31 May 2026 release notes](https://www.thomsonreuters.com/en-us/help/sureprep/release-notes/1040scan-release-notes/2026-05-31-release-additive-api-new-ultratax-cs-fo)).

- **No CreateBinder** for binders that already exist. Each new document goes through UploadBinderDocuments, then SubmitBinder is called once.
- **The original `IsProcessedByAdditive` is reused**, because SurePrep says it "cannot be changed after the binder is submitted".
- **New tool `add_documents_to_binder`**, and a new **`Binder_Id`** Excel column for bulk runs and automation.
- **Retry workbooks carry `Binder_Id`.** A failed upload or submit continues the same binder; nothing is re-uploaded and no duplicate binder is created. This replaces the earlier advice to "finish or remove it in FileRoom".
- **Open with SurePrep:** whether binders without leadsheets also skip CreateBinder, and which binder statuses accept additional documents.

## Phase 3: background worker, notifications, parallel runs, export (v2.3)

- **Background worker** (`src/worker.py`, installed with `scripts/install_worker.ps1` as a logon task, no admin rights). It runs folder automation without Claude Desktop, for several folders, each in the environment chosen in chat when the job was added. It's managed from chat with `add_background_job`, `list_background_jobs` and `update_background_job`.
- **Notifications:** Teams Workflows webhook and/or SMTP email, for unattended runs only. Secrets are kept in Credential Manager.
- **Parallel binders:** `SUREPREP_MAX_CONCURRENCY`, default 1.
- **Export:** `export_run_history` writes an operational Excel record. It is **not** a feed for the firm-wide analytics dashboard, which already counts these submissions through SurePrep's own API log.
- **Data folder moved:** logs, run history, ledgers, locks and worker files now live in `%LOCALAPPDATA%\SurePrepBinderMCP`, outside OneDrive. History from earlier test runs in the project's `logs\` folder isn't migrated.
- **Settings move to `.env`,** because the worker cannot read the Claude Desktop config's `env` block.
- **Hardening from an independent review:**
  - Operating-system locks replace PID lock files.
  - Interrupted or failed binders keep their binder ID, so retries never duplicate.
  - Each automation run has its own stop signal.
  - SMTP TLS is verified.
  - One token refresh is shared by parallel requests.
  - The worker survives files briefly locked by OneDrive or readers.
- **Not tested on Windows from here:** the PowerShell scripts and the Task Scheduler setup.
