# SurePrep Binder MCP server: quick start

Create SurePrep binders from Claude Desktop through the **SurePrep V7 API**, one at a time or in bulk from an Excel file plus PDFs.

You need **Windows**, **Claude Desktop**, **Python 3.11+**, and a **SurePrep API application** (Client ID and Secret) for each environment and domain you'll use. Create the application in that environment's FileRoom → **Admin → API → App Management → New Application**. The secret is shown for only 60 seconds.

---

## 1. Install (once, about 5 minutes)

1. Unzip the package to **`C:\BinderCreationMCPServer`**. A folder outside OneDrive is best.
2. Open **PowerShell** and run:
   ```powershell
   cd C:\BinderCreationMCPServer
   powershell -ExecutionPolicy Bypass -File scripts\setup.ps1
   ```
   The script installs everything, creates the `DocumentDropBox` folder, and adds the server to Claude Desktop. It keeps a backup of your existing Claude config.
3. **Quit Claude Desktop from the system tray** (right-click the Claude icon → Quit) and open it again.
4. **Settings → Developer** should show **sureprep-binder: Running**.

## 2. Log in: one login per environment and domain

In a new chat, say for example:

> **Stage ADDITIVE-01**  or  **Prod FIRM-XYZ**

- The first time for each environment and domain, a **"SurePrep login" window** opens on your screen. It may be behind Claude, so check the taskbar.
- Enter that domain's **Client ID and Secret**. Tick **"Remember on this computer"** to save them in Windows Credential Manager.
- Next time, the same message logs in immediately. Other domains ask once for **their own** login.
- To finish, or to switch to another environment or domain, say **"log off"**. Then name the next one, e.g. **"Stage FIRM-ABC"**. Your remembered login stays saved.
- To change a login, say **"re-enter credentials"**. To remove one, say **"forget the login for Prod FIRM-XYZ"**.
- **Never paste a Client Secret into the chat.**

## 3. Create binders in bulk

1. After logging in, say **"give me the Bulk Binder Creation Excel for this domain"**. Claude reads your domain's service types, templates and office locations from SurePrep and saves **`Bulk Binder Creation - <ENV> <DOMAIN> - template.xlsx`** in your **Downloads** folder.
   - The green columns `service_Type_ID`, `template_ID` and `office_Location_ID` are **drop-downs of names**, such as *Outsource Offshore*, *GoSystem Tax RS-2025-1041 - SurePrep Predefined* and *Irvine*. You no longer need Swagger to find IDs. Leave `BinderTypeId` blank: it's taken from the template.
   - Fill one row per binder, save it as **`Bulk Binder Creation.xlsx`**, and put it in `DocumentDropBox` with the documents.
   - The file only works for the environment and domain it was made for. Ask for a new one for each domain, or when an office or template has been added.
   - Required columns: `unique_Identifier`, `email`, `locator_No`, `service_Type_ID`, `template_ID`, `office_Location_ID`. Numeric IDs still work, as does the old sample file in `templates\`.
   - **7216 consent is not an Excel column.** The server sends `1` for every new binder (`SUREPREP_7216_CONSENT` in `.env`).
2. Put each client's documents in the same folder, named **`{locator_No}_anything.pdf`**, for example `ABC123_W2.pdf`.
3. Close Excel, then in chat say **"process the DocumentDropBox"**.
4. Claude runs a **dry run** first. Nothing is sent yet. Since 2.11 it also checks what your domain requires (for example a custom field) and flags those rows. For each row it shows **NEW binder** or **ADD to binder X**, Additive, OCR and the documents. Reply **"go"** to create, upload and submit. On **Prod**, Claude asks you to confirm explicitly.
5. The Excel file and documents are then moved to **`DocumentDropBox\Archive\<run>\`**: `Processed` for binders that went through, or `Failed` with a ready-to-fix retry workbook. A **Results** workbook there lists the status, binder ID, **time taken** and any error per row; the chat summary shows the same times and the run's total. Nothing is ever deleted, and the drop box is left empty for the next batch.

**Other things you can ask:**
- *"Create a binder for …"* creates a single binder.
- *"Add these documents to binder 123456"* adds documents to an existing binder; no new binder is created.
- *"What's the status of my binders?"* checks every binder of your last run (or *"status of binder 49775383"*, *"status for CCHSIM1_86"*) live in SurePrep. It only reads, so nothing changes.
- *"Tell me everything about binder 49775383"* (or *"why is binder 49775383 stuck?"*) gives one answer with its details, status, latest audit entries, pending items and a next step. It only reads. *(2.11)*
- *"What needs my attention today?"* sorts your recent binders into ready for review, waiting on the client, no recent activity and needs fixing, each with a next step. *(2.12)*
- *"What's missing for binder 730585?"* / *"Draft the follow-up for binder 730585"* lists the binder's missing items and drafts an email for you to review; nothing is sent. *(2.12)*
- *"Show the final documents for binder 730797"* / *"Download the final documents for binder 730797"* lists or saves the SPbinder PDF and the other finished files (to Downloads\SurePrep\...). *"Print binder 730797"* has SurePrep make them - you confirm first. *"Tell me when new final documents appear"* adds this to your status alerts. *(2.13)*
- *"Open binder 730797"* opens it in the SurePrep desktop app (SPbinder) on your PC, signed in with your SurePrep login email. *(2.14)*
- *"Change the status of binders 730581 and 730797 to Ready for Review"*, *"make anna@firm.com the owner of binder 730581"*, *"set project ID P-100 on binder 730581"* - or an Excel file with Binder_ID / Action / New_Value - shows a preview first; nothing changes until you say yes. *"Undo bulk update &lt;id&gt;"* previews putting the old values back. *(2.15)*
- *"Roll forward 2025 to 2026"* makes next season's bulk Excel, pre-filled and with the 2026 templates picked; you review it, then the usual dry run. *(2.16)*
- *"Sort the loose documents in the drop folder"* suggests which client each PDF belongs to and a `<Locator>_` name - read on your PC only; nothing is renamed until you say yes. *(2.16)*
- *"Tell me when my binders change status, with a morning summary at 08:30"* sets up Teams/email alerts through the background worker. *(2.12)*
- *"Show this month's dashboard"* opens a one-page dashboard of the binders you made, time per binder and, if you say how many minutes a binder takes by hand, the estimated time saved. *(2.11)*
- *"Open the review wizard for binder 49775383, my email is you@firm.com"* opens SurePrep's Review Wizard for that binder in your browser. To skip the email each time, set `SUREPREP_REVIEWER_EMAIL` in `.env`.
- **Paste and attach:** paste a binder row (header and values copied from Excel), attach the documents and say *"create this binder"*. Claude saves the documents in `ChatUploads`, shows a preview, and creates the binder after you say *go*. Use test documents here; keep real client documents in the drop box.
- *"Export the run history"* writes an Excel file listing every binder created.
- *"Watch the DocumentDropBox every 5 minutes"* switches on automatic pick-up while Claude Desktop is open.
- **Background worker** (runs even when Claude Desktop is closed): see README §3b.

## 4. If something goes wrong

| Message | What to do |
|---|---|
| `CERTIFICATE_VERIFY_FAILED` | The corporate network certificate isn't trusted. Re-run `setup.ps1`. If it still fails, ask IT for the root certificate and set `SUREPREP_CA_BUNDLE` in `.env` (README §5). |
| Login failed `[HTTP 401]` | Wrong environment or incomplete secret. Say "re-enter credentials". The app must be created in **that** environment's FileRoom. |
| `[1000] … field is required` | Fill in the named column. For fields your domain always needs, add them to `SUREPREP_REQUIRED_FIELDS_<ENV>_<DOMAIN>` in `.env`, so the dry run checks them. |
| `[1094] The Custom Field is required` | Fill `custom_Field`, or switch the custom field off under FileRoom → Admin → Account Setup → Custom Fields. |
| `[1107] select at least one document for OCR` | Keep `SUREPREP_UPLOAD_IS_OCR=1` (the default), then add a document to that binder. |
| `[1048] Template ID not found` | Use a template ID from **that** environment and domain. |
| "This exact Excel file was already processed" | Duplicate protection. Change the file, or ask to process it again only if the first attempt created nothing. |
| No login window appears | Check the taskbar for "SurePrep login". If Python has no window support, setup prints a one-line alternative. |

**Logs** (tokens, secrets and SSNs are masked): `%LOCALAPPDATA%\SurePrepBinderMCP\logs\sureprep_mcp_v7.log`

## 5. Safety rules built in

- **Environment first.** Nothing runs until you choose an environment and domain, and every reply shows which one is active.
- **No duplicates.** A binder is submitted only if all its documents uploaded. The same Excel file is never processed twice by accident, and retries continue the same binder.
- **Files are kept.** Nothing is deleted: automation moves files into `Archive\<run>\Processed` or `Failed`.
- **Secrets stay safe.** Logins live only in Windows Credential Manager or the session's memory, never in files or the chat.

**Update to a new version:** unzip over the same folder (your `.env`, `venv` and drop box are kept), run `scripts\setup.ps1 -SkipTests`, then restart Claude Desktop. Full details are in **README.md**.
