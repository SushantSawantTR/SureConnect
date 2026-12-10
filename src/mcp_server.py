#!/usr/bin/env python3
"""
SurePrep Binder MCP Server - V7 API edition.

The SurePrep environment (Stage / Prod) is chosen by the user in chat at the
start of every session - nothing is preselected in config.

Tools
  select_environment      Choose STAGE or PROD for this session, then log in to it (always first)
  authenticate            Re-authenticate to the selected environment
  log_off                 End the session (environment, domain, token) so another environment/domain can be chosen
  set_folder_path         Choose the folder that holds the Excel file and client documents
  validate_bulk_file      Dry run: check every Excel row and its documents, send nothing
  create_bulk_binders     Create, upload and submit binders for every row of an Excel file
  create_single_binder    Create, upload and submit one binder
  add_documents_to_binder Upload new documents to an EXISTING binder, then SubmitBinder (no CreateBinder)
  get_binder_status       Current SurePrep status of binders (by ID, by Locator_No, or the latest run) - read-only
  launch_review_wizard    Open SurePrep's Review Wizard for a binder in the user's browser
  prepare_chat_upload     Create a ChatUploads/<run> folder for documents attached in chat
  create_binders_from_chat Binder details pasted in chat + those documents: preview, then create (bulk pipeline)
  enable_automation       Watch the folder and process the Excel file every N minutes
  disable_automation      Stop watching
  check_automation_status Environment, token, automation state and last run
  get_run_history         Recent runs with per-binder status and binder IDs
  create_excel_template   Write a blank V7 bulk template with a field guide
  create_domain_excel     Bulk Excel for the logged-in environment + domain, with drop-downs of its service
                          types, templates and office locations (read live from SurePrep)
  add_background_job      Watch a folder with the background worker (runs without Claude Desktop)
  list_background_jobs    Background worker health and every job's state
  update_background_job   Pause / resume / remove a background job
  export_run_history      Excel export of run history (one row per binder) for reporting
"""

from __future__ import annotations

import asyncio
import json
import re
import os
import logging
import sys
from pathlib import Path
from datetime import datetime
from typing import Any, Dict, List

sys.path.insert(0, str(Path(__file__).resolve().parent))

from mcp.server import Server
from mcp.server.stdio import stdio_server
from mcp.types import TextContent, Tool

from automation_scheduler import AutomationScheduler
from binder_fields import CONFIG_MANAGED_KEYS, ENGAGEMENT_FIELDS, REQUIRED_KEYS, SUBMIT_FIELDS, UPLOAD_FIELDS
from file_handler import excel_files
from config import PROJECT_ROOT, load_settings
import chat_request
import credential_prompt
from credentials import (delete_credentials, forget_session, load_credentials, normalize_domain,
                         remember_for_session, save_credentials, saved_domains)
from environment import EnvironmentSession
from excel_io import write_domain_template, write_history_export, write_template
import lookups
from file_lock import folder_lock_path, lock_owner, release, try_acquire
from jobs import JobStore
from notifier import Notifier
from logging_setup import setup_logging
from processor import BinderProcessor, format_seconds
from sureprep_client import SurePrepV7Client

__version__ = "2.10.0-v7"

settings = load_settings()


# ----------------------------------------------------------------- logging
setup_logging(settings.log_dir, "sureprep_mcp_v7.log", settings.log_level)
logger = logging.getLogger("sureprep_mcp")

# ------------------------------------------------------------------- state
STATE_FILE = settings.data_dir / "server_state.json"  # no secrets in here; outside OneDrive


def load_state() -> Dict[str, Any]:
    try:
        return json.loads(STATE_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_state(**updates: Any) -> None:
    state = load_state()
    state.update(updates)
    STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
    STATE_FILE.write_text(json.dumps(state, indent=2, default=str), encoding="utf-8")


client = SurePrepV7Client(settings, lambda: load_credentials(settings.environment, settings.domain))
processor = BinderProcessor(client, settings)
notifier = Notifier(settings)
scheduler = AutomationScheduler(processor, notifier, source="Claude Desktop automation")
job_store = JobStore(settings.worker_dir, settings.lock_dir)


def _busy_reason() -> str | None:
    if scheduler.is_running:
        return "folder automation is running"
    if processor.lock.locked():
        return "a binder run is in progress"
    return None


session = EnvironmentSession(settings, busy=_busy_reason, on_switch=client.reset)

SERVER_INSTRUCTIONS = f"""SurePrep Binder server (V7 API).
BEFORE using any other SurePrep tool in a conversation, ask the user which SurePrep environment to use:
{" or ".join(settings.profiles[e].display for e in settings.allowed_environments)}.
Never choose, assume or reuse an environment the user has not named in this conversation.
Call select_environment with exactly what the user answered; it logs in to that environment.
If the user names a SurePrep domain/firm (e.g. "Prod, domain FirmA"), pass it as `domain` - every domain has its
own Client ID/Secret. If no login is known for that environment+domain, a LOGIN WINDOW opens on the user's screen:
tell the user to look for it and type the Client ID/Secret there. NEVER ask the user to type a Client Secret into
the chat. To change a login, call authenticate (or select_environment) with reenter_credentials=true.
If the user says "log off", "log out", "sign out" or wants to start again with another environment or domain,
call log_off, then ask which environment (and domain) to use next. log_off keeps the remembered login unless
the user explicitly asks to forget/delete it (forget_saved_login=true).
When the user asks for the bulk Excel / 'Bulk Binder Creation' file or a template for their domain, call
create_domain_excel (drop-downs of that domain's service types, templates and offices). Names picked from those
drop-downs are turned back into IDs automatically when the file is validated or processed.
If any tool replies that no environment is selected (or the selection expired), ask the user again.
Every response starts with the environment banner - mention it to the user when reporting results.
When the user asks for the status of binders, call get_binder_status (by binder IDs, Locator_No, or the latest run)
and show the result as a table: Binder ID / Locator / Status / Status date.
When the user PASTES binder details (rows copied from Excel, or field: value lines) and wants binders created from
them, usually with documents ATTACHED to the chat:
  1. call prepare_chat_upload (pass the locator) -> it returns a new folder on the user's PC;
  2. save every attached document into that folder with your file tools for the user's computer, named
     <locator_No>_<original name> (one binder: any name is fine, the server adds the prefix). If you cannot save files
     to the user's computer, ask the user to copy the documents into that folder (prepare_chat_upload with
     open_folder=true opens it) - never re-type or encode a document's content into a tool call;
  3. call create_binders_from_chat with pasted_text = the user's pasted text exactly, and documents_folder = that
     folder. This is a PREVIEW (nothing is sent). Show it, then wait for the user to say go;
  4. call create_binders_from_chat again with preview=false (and confirm_production=true only after explicit Prod
     confirmation). Report binder ID, status and time taken per row.
When the user asks to review a binder / start or open the Review Wizard, call launch_review_wizard with the binder
(ID or Locator_No) and the reviewer's email AS THE USER GAVE IT (or leave it out if SUREPREP_REVIEWER_EMAIL is set).
Never guess or fill in an email address yourself. The wizard link opens in the user's browser; it is a personal sign-in
link, so do not ask for it to be shown in chat unless the user explicitly asks for the link.
When you report a run's binders (e.g. as a table of Row / Locator / Binder ID), include a "Time taken" column with
each binder's time from the tool result (the "· 12.4 s" part of its line), and the run's total time.
For PROD, actions that create binders also require confirm_production=true, which you may only pass
after the user has explicitly confirmed that specific action."""

server = Server("sureprep-binder", version=__version__, instructions=SERVER_INSTRUCTIONS)

# Tools that work without a selected environment (local or safety-only).
UNGATED_TOOLS = {"select_environment", "set_folder_path", "check_automation_status", "get_run_history",
                 "create_excel_template", "disable_automation", "list_background_jobs", "update_background_job",
                 "export_run_history", "forget_credentials", "log_off", "prepare_chat_upload"}


def text(message: str) -> List[TextContent]:
    return [TextContent(type="text", text=message)]


def env_banner() -> str:
    return settings.banner


# Replaceable in tests. Opens the login window on the user's screen (blocking -> run in a thread).
credential_prompt_fn = credential_prompt.prompt_credentials


def current_folder() -> Path | None:
    folder = load_state().get("folder_path")
    return Path(folder) if folder else None


def production_guard(args: Dict[str, Any]) -> str | None:
    if settings.is_production and not args.get("confirm_production"):
        return (
            f"⛔ This server is pointed at {env_banner()}.\n"
            "This action creates REAL binders. Repeat the request with confirm_production=true if that is intended."
        )
    return None


# ------------------------------------------------------------------- tools
_JSON_TYPES = {"str": {"type": "string"}, "int": {"type": "integer"}, "bool": {"type": "boolean"},
               "list": {"type": "array", "items": {"type": "string"}}}
CONFIRM_PROD = {"type": "boolean", "description": "Required (true) in PROD - pass only after the user explicitly confirmed this action."}
UPLOAD_OPTIONS = {
    "isOCR": {"type": "integer", "enum": [0, 1], "description": "Upload documents for OCR (overrides SUREPREP_UPLOAD_IS_OCR for this run; an Excel isOCR column wins per row)"},
    "isK1Document": {"type": "integer", "enum": [0, 1], "description": "Upload documents as K-1 documents (overrides SUREPREP_UPLOAD_IS_K1 for this run; Excel column wins per row)"},
}


def run_options(args: Dict[str, Any]) -> Dict[str, int]:
    return {k: int(args[k]) for k in UPLOAD_OPTIONS if args.get(k) is not None}


def single_binder_schema() -> Dict[str, Any]:
    props: Dict[str, Any] = {}
    for spec in ENGAGEMENT_FIELDS + SUBMIT_FIELDS + UPLOAD_FIELDS:
        if spec.key in CONFIG_MANAGED_KEYS:
            continue  # e.g. Is7216ConsentReceived comes from SUREPREP_7216_CONSENT
        props[spec.key] = dict(_JSON_TYPES[spec.type], description=spec.description)
    props["documents_folder"] = {"type": "string", "description": "Folder with {Locator_No}_* documents (default: folder set with set_folder_path)"}
    props["confirm_production"] = CONFIRM_PROD
    return {"type": "object", "properties": props, "required": list(REQUIRED_KEYS)}


@server.list_tools()
async def list_tools() -> List[Tool]:
    return [
        Tool(name="select_environment",
             description=("ALWAYS CALL FIRST. Selects the SurePrep environment for this session and logs in to it. "
                          "Pass ONLY the environment the user explicitly named in this conversation (e.g. 'Prod env', 'Stage'); "
                          "never pick one yourself. All later API calls go to this environment."),
             inputSchema={"type": "object", "properties": {
                 "environment": {"type": "string",
                                 "description": ("The environment exactly as the user named it. Available: "
                                                 + ", ".join(settings.profiles[e].display for e in settings.allowed_environments))},
                 "domain": {"type": "string", "description": "Optional SurePrep domain/firm the user named, e.g. 'FirmA'. Each domain has its own Client ID/Secret."},
                 "reenter_credentials": {"type": "boolean", "description": "Open the login window even if a login is remembered (to change it)"}},
                 "required": ["environment"]}),
        Tool(name="authenticate",
             description=("Log in again to the selected environment/domain. If no login is known - or reenter_credentials=true - "
                          "a login window opens on the user's screen for the Client ID/Secret (never typed in chat)."),
             inputSchema={"type": "object", "properties": {
                 "force": {"type": "boolean", "description": "Request a new token even if the current one is valid"},
                 "reenter_credentials": {"type": "boolean", "description": "Open the login window to enter a new Client ID/Secret"}}}),
        Tool(name="log_off",
             description=("Log off from the current SurePrep environment + domain: discards the token, forgets a session-only "
                          "login and clears the environment selection, so the user can choose another environment or domain "
                          "with select_environment. The remembered login (Credential Manager) is KEPT unless forget_saved_login=true. "
                          "Refused while a binder run is in progress. Background worker jobs are not affected."),
             inputSchema={"type": "object", "properties": {
                 "forget_saved_login": {"type": "boolean", "description": "Also delete the remembered login for this environment + domain (only if the user explicitly asked)"},
                 "stop_automation": {"type": "boolean", "description": "Stop folder automation first if it is running (only if the user agreed)"}}}),
        Tool(name="forget_credentials",
             description="Forget the remembered login for an environment + domain (removes it from Windows Credential Manager and this session)",
             inputSchema={"type": "object", "properties": {
                 "environment": {"type": "string", "description": "STAGE or PROD"},
                 "domain": {"type": "string", "description": "Domain/firm name (blank = the environment's default login)"}},
                 "required": ["environment"]}),
        Tool(name="set_folder_path",
             description="Set the folder containing 'Bulk Binder Creation.xlsx' and the client documents named {Locator_No}_*.pdf",
             inputSchema={"type": "object", "properties": {"folder_path": {"type": "string"}}, "required": ["folder_path"]}),
        Tool(name="validate_bulk_file",
             description=("Dry run. Checks every Excel row (required fields incl. SUREPREP_REQUIRED_FIELDS, types, duplicates) and "
                          "shows per row: NEW binder or ADD to binder X, Additive, OCR/K-1 flags and the document names. "
                          "Sends nothing to SurePrep."),
             inputSchema={"type": "object", "properties": {"excel_file_path": {"type": "string", "description": "Default: <folder>/Bulk Binder Creation.xlsx"},
                                                           **UPLOAD_OPTIONS}}),
        Tool(name="create_bulk_binders",
             description=("Create, upload documents and submit a binder for every valid row of the Excel file. Rows with a Binder_Id "
                          "ADD documents to that existing binder instead (no CreateBinder). A binder is submitted only if all its "
                          "documents uploaded. Writes a Results workbook."),
             inputSchema={"type": "object", "properties": {
                 "excel_file_path": {"type": "string", "description": "Default: <folder>/Bulk Binder Creation.xlsx"},
                 "archive_files": {"type": "boolean", "description": "Move the Excel and documents into Archive/<run>/Processed|Failed afterwards, never deleting them (default: true, set by SUREPREP_MANUAL_ARCHIVE). Pass false only if the user asks to leave the files in place."},
                 "allow_reprocess": {"type": "boolean", "description": "Process even if this exact Excel file was processed before (default false)"},
                 **UPLOAD_OPTIONS,
                 "confirm_production": CONFIRM_PROD}}),
        Tool(name="create_single_binder",
             description="Create one binder (V7 CreateBinder fields), upload its {Locator_No}_* documents and submit it.",
             inputSchema=single_binder_schema()),
        Tool(name="add_documents_to_binder",
             description=("Add new documents to an EXISTING binder, as documented by SurePrep: CreateBinder is NOT called; "
                          "each {Locator_No}_* document is uploaded with UploadBinderDocuments, then SubmitBinder is called once. "
                          "The binder's original IsProcessedByAdditive value is reused (it cannot change after submission). "
                          "If Binder_Id is omitted, the most recent binder for the Locator_No in this environment's run history is used. "
                          "Uploaded documents are moved to Archive/<run>/Processed so they cannot be uploaded twice."),
             inputSchema={"type": "object", "properties": {
                 "Locator_No": {"type": "string", "description": "Client locator - the new documents are named {Locator_No}_*"},
                 "Binder_Id": {"type": "integer", "description": "Existing binder ID (default: latest binder for this Locator_No in run history)"},
                 "IsProcessedByAdditive": {"type": "integer", "enum": [0, 1], "description": "Only needed if the binder was not created by this server; must equal the original value"},
                 "IsInHouseProcess": {"type": "integer", "enum": [0, 1]},
                 "submit": {"type": "boolean", "description": "Call SubmitBinder after uploading (default true). Use false to upload in several batches and submit with the last one."},
                 **UPLOAD_OPTIONS,
                 "documents_folder": {"type": "string", "description": "Folder with the new documents (default: folder set with set_folder_path)"},
                 "confirm_production": CONFIRM_PROD}, "required": ["Locator_No"]}),
        Tool(name="get_binder_status",
             description=("Read the CURRENT status of binders from SurePrep (POST /V7/Binder/GetStatus, read-only - nothing is "
                          "changed). Give binder IDs, or a Locator_No (its latest binder in this environment's run history), or "
                          "nothing / latest_run=true for every binder of the most recent run in this environment + domain."),
             inputSchema={"type": "object", "properties": {
                 "binder_ids": {"type": "array", "items": {"type": "integer"}, "maxItems": 100, "description": "Binder IDs to check"},
                 "Locator_No": {"type": "string", "description": "Check the latest binder created for this locator"},
                 "latest_run": {"type": "boolean", "description": "Check every binder of the most recent run (default when nothing else is given)"}}}),
        Tool(name="launch_review_wizard",
             description=("Start SurePrep's Review Wizard for ONE binder (POST /V7/RWAPI2.0/LaunchReviewWizard) and open it in the "
                          "user's default browser on their PC. Needs the binder (Binder_Id, or Locator_No = its latest binder) and "
                          "the reviewer's SurePrep user email exactly as the user gave it (default: SUREPREP_REVIEWER_EMAIL in .env). "
                          "The returned link signs the user in, so it is not shown in chat unless show_link=true."),
             inputSchema={"type": "object", "properties": {
                 "Binder_Id": {"type": "integer", "description": "Binder to review"},
                 "Locator_No": {"type": "string", "description": "Instead of Binder_Id: review the latest binder for this locator"},
                 "Email": {"type": "string", "description": "Reviewer's SurePrep user email, as the user gave it. Never guess it."},
                 "show_link": {"type": "boolean", "description": "Also return the full link in chat (only if the user asks for it)"}}}),
        Tool(name="prepare_chat_upload",
             description=("Create a new folder on the user's PC (ChatUploads/<timestamp-locator>, separate from the drop box) for "
                          "documents ATTACHED in chat. Save the attachments into the returned folder, then call "
                          "create_binders_from_chat. Creates nothing in SurePrep."),
             inputSchema={"type": "object", "properties": {
                 "Locator_No": {"type": "string", "description": "Locator of the (first) binder, used in the folder name"},
                 "open_folder": {"type": "boolean", "description": "Open the folder in Explorer so the user can copy files in"}}}),
        Tool(name="create_binders_from_chat",
             description=("Create binders from details PASTED in chat (header row + up to 20 rows copied from Excel, or "
                          "'field: value' lines) with the documents in documents_folder (from prepare_chat_upload). Names "
                          "work for service type / template / office (same as the domain Excel). preview=true (default) is a "
                          "dry run that sends nothing; call again with preview=false after the user says go. Same pipeline "
                          "as bulk runs: Prod confirmation, duplicate protection, archive, Results.xlsx, time taken."),
             inputSchema={"type": "object", "properties": {
                 "pasted_text": {"type": "string", "description": "The binder details exactly as the user pasted them"},
                 "rows": {"type": "array", "items": {"type": "object"}, "maxItems": 20,
                          "description": "Instead of pasted_text: one object per binder, {column: value}"},
                 "documents_folder": {"type": "string", "description": "Folder returned by prepare_chat_upload"},
                 "preview": {"type": "boolean", "description": "Default true = dry run only. false = create, upload and submit"},
                 "allow_repeat": {"type": "boolean", "description": "Create again even though this exact request already created binders (only if the user insists)"},
                 **UPLOAD_OPTIONS,
                 "confirm_production": CONFIRM_PROD}, "required": ["documents_folder"]}),
        Tool(name="enable_automation",
             description="Watch the folder and process 'Bulk Binder Creation.xlsx' automatically every N minutes. Processed files are archived, never deleted.",
             inputSchema={"type": "object", "properties": {
                 "interval_minutes": {"type": "integer", "minimum": 1},
                 "folder_path": {"type": "string", "description": "Default: folder set with set_folder_path"},
                 "confirm_production": CONFIRM_PROD}, "required": ["interval_minutes"]}),
        Tool(name="disable_automation", description="Stop folder automation", inputSchema={"type": "object", "properties": {}}),
        Tool(name="check_automation_status",
             description="Show the API environment, token status, automation state, statistics and the last run",
             inputSchema={"type": "object", "properties": {}}),
        Tool(name="get_run_history",
             description="Recent runs with per-binder status, binder IDs and errors",
             inputSchema={"type": "object", "properties": {"limit": {"type": "integer", "minimum": 1, "maximum": 50}}}),
        Tool(name="create_excel_template",
             description="Write a blank V7 'Bulk Binder Creation' template (with a field guide sheet) into a folder",
             inputSchema={"type": "object", "properties": {"destination_folder": {"type": "string", "description": "Default: folder set with set_folder_path"}}}),
        Tool(name="create_domain_excel",
             description=("Create the 'Bulk Binder Creation' Excel for the CURRENTLY SELECTED environment + domain. It reads the "
                          "domain's service types, office locations and binder templates live from SurePrep (read-only Lookup "
                          "calls) and gives service_Type_ID, office_Location_ID and template_ID drop-downs of NAMES "
                          "(templates as <TaxSoftware>-<TaxYear>-<Name>). Use this when the user asks for the bulk Excel/template. "
                          "The file is saved in the user's DOWNLOADS folder (not the drop folder): the user fills it in and then "
                          "drops it, as 'Bulk Binder Creation.xlsx', into the drop folder with the documents. "
                          "Never overwrites an existing file."),
             inputSchema={"type": "object", "properties": {
                 "destination_folder": {"type": "string", "description": "Only if the user names another folder. Default: the user's Downloads folder"},
                 "open_file": {"type": "boolean", "description": "Also open the file in Excel (only if the user asks)"}}}),
        Tool(name="add_background_job",
             description=("Have the BACKGROUND WORKER watch a folder in the CURRENTLY SELECTED environment - it keeps running when "
                          "Claude Desktop is closed. Same safe pipeline as enable_automation. Several folders can be watched, "
                          "each in its own environment."),
             inputSchema={"type": "object", "properties": {
                 "folder_path": {"type": "string", "description": "Default: folder set with set_folder_path"},
                 "check_seconds": {"type": "integer", "minimum": 15, "description": "How often to look for the Excel file (default 60)"},
                 "confirm_production": CONFIRM_PROD}}),
        Tool(name="list_background_jobs",
             description="Background worker health (running or not) and each job's folder, environment, last check, last run and errors",
             inputSchema={"type": "object", "properties": {}}),
        Tool(name="update_background_job",
             description="Pause, resume or remove a background job by its ID (see list_background_jobs)",
             inputSchema={"type": "object", "properties": {
                 "job_id": {"type": "string"},
                 "action": {"type": "string", "enum": ["pause", "resume", "remove"]},
                 "confirm_production": CONFIRM_PROD}, "required": ["job_id", "action"]}),
        Tool(name="export_run_history",
             description="Write an Excel export of run history (one row per binder: environment, status, binder ID, error) for reporting",
             inputSchema={"type": "object", "properties": {
                 "days": {"type": "integer", "minimum": 1, "description": "Look-back window (default 30)"},
                 "environment": {"type": "string", "description": "STAGE, PROD or ALL (default ALL)"},
                 "destination_folder": {"type": "string", "description": "Default: <project>/exports"}}}),
    ]


@server.call_tool()
async def call_tool(name: str, arguments: Any) -> List[TextContent]:
    args = arguments or {}
    logger.info("Tool called: %s", name)
    handlers = {
        "select_environment": handle_select_environment,
        "forget_credentials": handle_forget_credentials,
        "log_off": handle_log_off,
        "authenticate": handle_authenticate,
        "set_folder_path": handle_set_folder_path,
        "validate_bulk_file": handle_validate_bulk_file,
        "create_bulk_binders": handle_create_bulk_binders,
        "create_single_binder": handle_create_single_binder,
        "add_documents_to_binder": handle_add_documents,
        "get_binder_status": handle_binder_status,
        "launch_review_wizard": handle_review_wizard,
        "prepare_chat_upload": handle_prepare_chat_upload,
        "create_binders_from_chat": handle_binders_from_chat,
        "enable_automation": handle_enable_automation,
        "disable_automation": handle_disable_automation,
        "check_automation_status": handle_status,
        "get_run_history": handle_history,
        "create_excel_template": handle_template,
        "create_domain_excel": handle_domain_excel,
        "add_background_job": handle_add_job,
        "list_background_jobs": handle_list_jobs,
        "update_background_job": handle_update_job,
        "export_run_history": handle_export,
    }
    handler = handlers.get(name)
    if handler is None:
        return text(f"Unknown tool: {name}")
    if name not in UNGATED_TOOLS:
        if not session.check_active():
            return text(session.gate_message())
        session.touch()
    try:
        return await handler(args)
    except Exception as exc:
        logger.exception("Tool %s failed", name)
        return text(f"❌ {name} failed: {type(exc).__name__}: {exc}")


# ---------------------------------------------------------------- handlers
async def handle_select_environment(args: Dict[str, Any]) -> List[TextContent]:
    previous = (settings.profile, settings.domain)
    ok, message = session.select(str(args.get("environment", "")), str(args.get("domain") or ""))
    if not ok:
        return text(message)
    lines = []
    if previous[0] is not None and (previous[0].name, previous[1]) != (settings.profile.name, settings.domain):
        was = previous[0].display + (f" / {previous[1]}" if previous[1] else "")
        lines.append(f"(switched from {was}; the previous token was discarded)")
    login_ok, login_lines = await _login(reenter=bool(args.get("reenter_credentials")))
    lines = [f"Environment selected: {env_banner()}"] + lines + login_lines
    if settings.is_production:
        lines.insert(1, "⚠️ PRODUCTION: actions that create binders will create REAL binders and need explicit confirmation.")
    if login_ok:
        lines.append(f"The selection lasts until {settings.environment_idle_minutes} minutes of inactivity or a Claude Desktop restart.")
        lines.append("\nNext: set_folder_path, then validate_bulk_file / create_bulk_binders / create_single_binder / enable_automation")
    return text("\n".join(lines))


async def _login(reenter: bool = False) -> tuple[bool, List[str]]:
    """
    Log in to the selected environment + domain. If no login is known (or reenter=True), open the login
    window on the user's screen. Session-only unless the user ticks "Remember".
    """
    env, domain = settings.environment, settings.domain
    creds = None if reenter else load_credentials(env, domain)
    prompted = None
    if creds is None:
        who = settings.profile.display + (f" / domain {domain}" if domain else "")
        try:
            prompted = await asyncio.to_thread(credential_prompt_fn, who, domain, 300, saved_domains(env))
        except credential_prompt.PromptUnavailable as exc:
            return False, [f"❌ No login for {who}, and the login window could not open ({exc}).",
                           f"   Save it once in PowerShell: python scripts\\store_credentials.py --env {env}"
                           + (f" --domain {domain}" if domain else "") + " --test"]
        if prompted is None:
            return False, ["❌ Login cancelled (the window was closed or timed out after 5 minutes). Nothing was sent to SurePrep.",
                           "   Say 're-enter credentials' to open the login window again."]
        typed_domain = normalize_domain(prompted.domain)
        if typed_domain != domain:  # the user typed a different domain in the window - follow it
            ok, msg = session.select(env, typed_domain)
            if not ok:
                return False, [msg]
            domain = typed_domain
        remember_for_session(env, domain, prompted.client_id, prompted.client_secret)

    result = await client.authenticate(force=prompted is not None)
    who = settings.profile.display + (f" / domain {domain}" if domain else "")
    if not result.success:
        if prompted is not None:
            forget_session(env, domain)  # never keep a login that did not work
        return False, [f"❌ Login to {who} failed: {result.message}",
                       "   Say 're-enter credentials' to open the login window and type the Client ID/Secret again."]
    lines = [f"✅ Logged in to {who} - token valid until {client.token_status()['token_expires_utc']} (UTC), refreshed automatically."]
    if prompted is not None:
        if prompted.remember:
            try:
                save_credentials(env, prompted.client_id, prompted.client_secret, domain)
                lines.append("🔐 Login remembered on this computer (Windows Credential Manager) for "
                             f"{who} - you won't be asked again for this domain.")
            except Exception as exc:
                lines.append(f"⚠️ Could not save the login ({type(exc).__name__}); it is kept for this session only.")
        else:
            lines.append("🔐 Login kept for this session only - you'll be asked again after Claude Desktop restarts.")
    return True, lines


def _credential_help() -> str:
    return "Say 're-enter credentials' to open the login window and type this environment/domain's Client ID/Secret."


async def handle_authenticate(args: Dict[str, Any]) -> List[TextContent]:
    if args.get("force") and not args.get("reenter_credentials"):
        client.reset()
    ok, lines = await _login(reenter=bool(args.get("reenter_credentials")))
    return text("\n".join([env_banner()] + lines + (["\nNext: set_folder_path"] if ok else [])))


async def handle_forget_credentials(args: Dict[str, Any]) -> List[TextContent]:
    from config import resolve_environment_name

    env = resolve_environment_name(str(args.get("environment", "")))
    if env is None:
        return text("❌ Unknown environment. Use STAGE or PROD.")
    domain = normalize_domain(args.get("domain"))
    delete_credentials(env, domain)
    if settings.environment == env and settings.domain == domain:
        client.reset()
    who = env.upper() + (f" / domain {domain}" if domain else " (default login)")
    return text(f"✅ Login for {who} forgotten (Credential Manager and this session). "
                f"Remembered logins left for {env.upper()}: {', '.join(saved_domains(env)) or 'none'}")


async def handle_log_off(args: Dict[str, Any]) -> List[TextContent]:
    if settings.profile is None:
        return text("⚪ No environment is selected - you are already logged off.\n"
                    f"To start, tell me the environment ({session.options_text()}) and, if needed, the domain.")
    env, domain = settings.environment, settings.domain
    who = settings.profile.display + (f" / domain {domain}" if domain else "")
    if processor.lock.locked():
        return text(f"{env_banner()}\n⛔ A binder run is in progress in {who}. Log off when it has finished "
                    "(check_automation_status shows progress).")
    if scheduler.is_running:
        if not args.get("stop_automation"):
            return text(f"{env_banner()}\n⛔ Folder automation is running in {who} and needs this login.\n"
                        "Ask the user whether to stop it, then call log_off with stop_automation=true "
                        "(or disable_automation first).")
        scheduler.stop("stopped at log off")
        await scheduler.wait_stopped(timeout=30)
        if scheduler.is_running or processor.lock.locked():
            return text(f"{env_banner()}\n⏳ Automation is finishing its current binder - log off again in a moment.")

    ok, message = session.end(f"You logged off from {who}.")
    if not ok:
        return text(message)
    forget_session(env, domain)  # a login entered without "Remember" is dropped
    lines = [f"👋 Logged off from {who}. The token was discarded and no environment is selected now."]
    if args.get("forget_saved_login"):
        delete_credentials(env, domain)
        lines.append(f"🗑️ The remembered login for {who} was deleted from this computer - "
                     "the login window will ask for the Client ID/Secret next time.")
    elif (domain or "(default)") in saved_domains(env):
        lines.append(f"🔐 The remembered login for {who} is kept - choosing it again logs in straight away.")
    else:
        lines.append(f"🔐 The login for {who} was for this session only and has been forgotten.")
    if job_store.load():
        lines.append("Background worker jobs are not affected (they use their own remembered logins).")
    lines.append(f"\nNext: tell me the environment ({session.options_text()}) and domain to use, e.g. 'Stage FirmB'.")
    return text("\n".join(lines))


async def handle_set_folder_path(args: Dict[str, Any]) -> List[TextContent]:
    folder = Path(args["folder_path"]).expanduser()
    if not folder.is_dir():
        return text(f"❌ Folder not found: {folder}")
    save_state(folder_path=str(folder))
    excel = folder / settings.excel_file_name
    return text(
        f"✅ Folder set: {folder}\n"
        f"Excel '{settings.excel_file_name}': {'found' if excel.exists() else 'not found yet'}\n\n"
        "Next steps:\n"
        "  • validate_bulk_file - dry run, nothing is sent\n"
        "  • create_bulk_binders / create_single_binder - manual\n"
        "  • enable_automation - watch this folder every N minutes"
    )


def _resolve_excel(args: Dict[str, Any]) -> tuple[Path | None, Path | None, str | None]:
    """Documents are always looked up next to the Excel file."""
    folder = current_folder()
    if args.get("excel_file_path"):
        excel = Path(args["excel_file_path"]).expanduser()
        folder = excel.parent
    elif folder:
        excel = folder / settings.excel_file_name
    else:
        return None, None, "❌ No folder set. Use set_folder_path first or pass excel_file_path."
    if not excel.exists():
        found = [n for n in excel_files(excel.parent) if " - Results " not in n and not n.startswith("Retry - ")]
        hint = (f"\nExcel files in that folder: {', '.join(found)}. Rename the right one to '{settings.excel_file_name}', "
                "or pass its excel_file_path.") if found else "\nThe folder contains no Excel files."
        return None, None, f"❌ Excel file not found: {excel}{hint}"
    return excel, folder, None


async def handle_validate_bulk_file(args: Dict[str, Any]) -> List[TextContent]:
    excel, folder, error = _resolve_excel(args)
    if error:
        return text(error)
    report = await processor.validate(excel, folder, run_options(args))
    return text(f"{env_banner()}\n{report.summary()}")


async def handle_create_bulk_binders(args: Dict[str, Any]) -> List[TextContent]:
    if (blocked := production_guard(args)):
        return text(blocked)
    excel, folder, error = _resolve_excel(args)
    if error:
        return text(error)
    if processor.lock.locked():
        return text("⏳ Another run (possibly automation) is in progress. Try again in a moment.")
    auth = await client.authenticate()
    if not auth.success:
        return text(f"❌ Not authenticated on {env_banner()}: {auth.message}")
    lock = folder_lock_path(settings.lock_dir, folder)
    if not try_acquire(lock, purpose=f"manual run: {folder}"):
        owner = lock_owner(lock) or {}
        return text(f"⏳ This folder is being processed right now ({owner.get('purpose', 'another process')}). Try again shortly.")

    async def locked_run():
        try:
            archive = settings.manual_archive if args.get("archive_files") is None else bool(args.get("archive_files"))
            return await processor.run_bulk(excel, folder, trigger="manual", archive=archive,
                                            allow_reprocess=bool(args.get("allow_reprocess")), run_options=run_options(args))
        finally:
            release(lock)

    # Shielded: if Claude cancels the tool call, the run still finishes cleanly and writes its results.
    report = await asyncio.shield(asyncio.ensure_future(locked_run()))
    return text(report.summary())


async def handle_create_single_binder(args: Dict[str, Any]) -> List[TextContent]:
    if (blocked := production_guard(args)):
        return text(blocked)
    folder = Path(args["documents_folder"]).expanduser() if args.get("documents_folder") else current_folder()
    if not folder or not folder.is_dir():
        return text("❌ No documents folder. Use set_folder_path or pass documents_folder.")
    auth = await client.authenticate()
    if not auth.success:
        return text(f"❌ Not authenticated on {env_banner()}: {auth.message}")
    if processor.lock.locked():
        return text("⏳ Another run (possibly automation) is in progress. Try again in a moment.")
    raw = {k: v for k, v in args.items() if k not in ("documents_folder", "confirm_production")}
    outcome = await asyncio.shield(asyncio.ensure_future(processor.process_single(raw, folder)))
    lines = [env_banner(), outcome.line()]
    if outcome.uploaded:
        lines.append("Uploaded: " + ", ".join(outcome.uploaded))
    lines.extend(f"⚠️ {w}" for w in outcome.warnings)
    return text("\n".join(lines))


async def handle_add_documents(args: Dict[str, Any]) -> List[TextContent]:
    if (blocked := production_guard(args)):
        return text(blocked)
    folder = Path(args["documents_folder"]).expanduser() if args.get("documents_folder") else current_folder()
    if not folder or not folder.is_dir():
        return text("❌ No documents folder. Use set_folder_path or pass documents_folder.")
    locator = str(args["Locator_No"]).strip()
    notes = []
    binder_id = args.get("Binder_Id")
    if not binder_id:
        found = processor.latest_binder_for_locator(locator)
        if not found:
            return text(f"{env_banner()}\n❌ No binder for '{locator}' in this server's {settings.profile.display} run history. "
                        "Ask the user for the Binder_Id.")
        binder_id = found["binder_id"]
        notes.append(f"Using binder {binder_id} for {locator} (last status {found.get('status')}, run {found.get('run_id')}).")
    if processor.lock.locked():
        return text("⏳ Another run (possibly automation) is in progress. Try again in a moment.")
    auth = await client.authenticate()
    if not auth.success:
        return text(f"❌ Not authenticated on {env_banner()}: {auth.message}")
    raw = {"Locator_No": locator, "Binder_Id": binder_id}
    for key in ("IsProcessedByAdditive", "IsInHouseProcess"):
        if args.get(key) is not None:
            raw[key] = args[key]
    submit = args.get("submit", True) is not False
    outcome = await asyncio.shield(asyncio.ensure_future(processor.process_single(
        raw, folder, submit=submit, trigger="add_documents", archive_uploaded=True, run_options=run_options(args))))
    lines = [env_banner(), *notes, outcome.line()]
    if outcome.uploaded:
        lines.append("Uploaded: " + ", ".join(outcome.uploaded))
    lines.extend(f"⚠️ {w}" for w in outcome.warnings)
    return text("\n".join(lines))


async def handle_enable_automation(args: Dict[str, Any]) -> List[TextContent]:
    if (blocked := production_guard(args)):
        return text(blocked)
    folder = Path(args["folder_path"]).expanduser() if args.get("folder_path") else current_folder()
    if not folder or not folder.is_dir():
        return text("❌ No valid folder. Use set_folder_path or pass folder_path.")
    if scheduler.is_running:
        return text("⚠️ Automation is already running. Disable it first to change folder or interval.")
    if (job := job_store.find_by_folder(str(folder))):
        return text(f"⚠️ Background job {job['id']} already watches this folder ({job['environment'].upper()}). "
                    "Use list_background_jobs / update_background_job instead.")
    auth = await client.authenticate()
    if not auth.success:
        return text(f"❌ Not authenticated on {env_banner()}: {auth.message}")
    interval = int(args["interval_minutes"])
    scheduler.start(folder, interval)
    save_state(folder_path=str(folder))
    return text(
        f"✅ Automation enabled on {env_banner()}\n"
        f"🔒 Automation stays on {settings.profile.display}; switching environment is blocked until it is disabled.\n"
        f"📂 Watching: {folder}\n⏱️ Every {interval} minute(s) for '{settings.excel_file_name}' (first check now)\n\n"
        "Each run: validate rows → create → upload → submit (only if all uploads succeed) → "
        "move files to Archive/<run>/Processed or Failed with Results.xlsx and a retry workbook.\n"
        "Files that match no row are left untouched. Nothing is deleted.\n"
        "Automation does not resume after a Claude Desktop restart - select the environment and enable it again."
    )


async def handle_disable_automation(args: Dict[str, Any]) -> List[TextContent]:
    busy = processor.lock.locked()
    stopped = scheduler.stop()
    stats = scheduler.stats
    if not stopped:
        return text("⚠️ Automation was not running.")
    note = ("\n⏳ A run was in progress: the current binder will finish, remaining rows go to the retry workbook."
            if busy else "")
    return text(f"✅ Automation disabled.{note}\nRuns: {stats['runs']} · Submitted: {stats['binders_submitted']} · Failed: {stats['binders_failed']}")


async def handle_status(args: Dict[str, Any]) -> List[TextContent]:
    session.check_active()
    token = client.token_status()
    s = scheduler.status()
    lines = [f"Environment: {env_banner()}"]
    if settings.profile:
        creds = load_credentials(settings.environment, settings.domain)
        expires = session.expires_at()
        source = {"session": "this session only", "credential-manager": "remembered on this computer",
                  "environment": "environment variable"}.get(creds.source, creds.source) if creds else None
        lines += [
            f"Selection: active{' until ' + expires.strftime('%H:%M') + ' unless used' if expires and not _busy_reason() else ' (held by automation/run)'}",
            f"Login ({settings.scope}): {source or 'none yet - the login window opens at the next login'}",
            f"Remembered logins for {settings.profile.display}: {', '.join(saved_domains(settings.environment)) or 'none'}",
            f"Token: {'valid until ' + str(token['token_expires_utc']) + ' UTC' if token['authenticated'] else 'not authenticated'}",
        ]
    else:
        if session.expired_reason:
            lines.append(session.expired_reason)
        lines.append(f"Ask the user which environment to use ({session.options_text()}) and call select_environment.")
    lines += [
        f"Folder: {current_folder() or 'not set'}",
        "",
        f"🤖 Automation: {'RUNNING ✅' if s['running'] else 'STOPPED ⏸️'}",
    ]
    if s["folder"]:
        lines += [f"   Watching: {s['folder']} every {s['interval_minutes']} min",
                  f"   Last check: {s['last_check'] or '-'} · Next: {s['next_check'] or '-'}"]
    if s["stopped_reason"] and not s["running"]:
        lines.append(f"   Stopped: {s['stopped_reason']}")
    if s["last_error"]:
        lines.append(f"   ⚠️ Last error: {s['last_error']}")
    st = s["stats"]
    lines.append(f"   Checks: {st['checks']} · Runs: {st['runs']} · Submitted: {st['binders_submitted']} · Failed: {st['binders_failed']}")
    if scheduler.last_report:
        lines += ["", "Last run:", scheduler.last_report.summary(max_lines=15)]
    jobs = job_store.load()
    lines += ["", _worker_line(), f"   Background jobs: {len(jobs)} (list_background_jobs for details)",
              f"🔔 Notifications: {', '.join(notifier.channels()) or 'none configured'} (notify on: {settings.notify_on})",
              f"⚙️ Parallel binders per run: {settings.max_concurrency}"]
    return text("\n".join(lines))


async def handle_history(args: Dict[str, Any]) -> List[TextContent]:
    records = processor.read_history(int(args.get("limit") or 10))
    if not records:
        return text("No runs recorded yet.")
    lines = []
    for r in records:
        counts = ", ".join(f"{k}={v}" for k, v in sorted((r.get("counts") or {}).items())) or "-"
        took = f" · total {format_seconds(r['duration_seconds'])}" if r.get("duration_seconds") is not None else ""
        lines.append(f"• {r['run_id']} [{r['trigger']}] {r['environment']} - {counts}{took}")
        if r.get("fatal_error"):
            lines.append(f"    ❌ {r['fatal_error']}")
        for b in r.get("binders", [])[:20]:
            lines.append(f"    {b.get('locator_no')}: {b.get('status')}{' #' + str(b['binder_id']) if b.get('binder_id') else ''}"
                         f"{' · ' + format_seconds(b['seconds']) if b.get('seconds') is not None else ''}"
                         f"{' - ' + b['error'] if b.get('error') else ''}")
        if r.get("results_file"):
            lines.append(f"    Results: {r['results_file']}")
    return text("\n".join(lines))


def _worker_mismatch(st: Dict[str, Any]) -> List[str]:
    """Settings the worker runs with that differ from this server's (the worker only reads .env)."""
    problems = []
    mine = {"data_dir": settings.data_dir, "log_dir": settings.log_dir, "lock_dir": settings.lock_dir}
    for key, value in mine.items():
        theirs = (st.get("paths") or {}).get(key)
        if theirs and Path(theirs) != Path(value):
            problems.append(f"{key}: worker {theirs} vs server {value}")
    for name, profile in settings.profiles.items():
        theirs = (st.get("urls") or {}).get(name)
        if theirs and theirs != profile.base_url:
            problems.append(f"{name.upper()} URL: worker {theirs} vs server {profile.base_url}")
    return problems


def _worker_line() -> str:
    if job_store.worker_alive():
        st = job_store.read_status()
        line = f"🟢 Background worker running (pid {st.get('pid')}, heartbeat {st.get('heartbeat')})"
        problems = _worker_mismatch(st)
        if problems:
            line += ("\n   ⚠️ The worker runs with DIFFERENT settings than this server - put shared settings in the "
                     "project .env file (the worker cannot see the Claude Desktop config):\n   - " + "\n   - ".join(problems))
        return line
    return ("🔴 Background worker is NOT running - jobs will not be processed until it is started.\n"
            "   Install/start it on this computer: powershell -ExecutionPolicy Bypass -File scripts\\install_worker.ps1")


async def handle_add_job(args: Dict[str, Any]) -> List[TextContent]:
    if (blocked := production_guard(args)):
        return text(blocked)
    folder = Path(args["folder_path"]).expanduser() if args.get("folder_path") else current_folder()
    if not folder or not folder.is_dir():
        return text("❌ No valid folder. Use set_folder_path or pass folder_path.")
    if scheduler.is_running and scheduler.folder and scheduler.folder.resolve() == folder.resolve():
        return text("⚠️ Chat automation already watches this folder. Disable it first (disable_automation).")
    if load_credentials(settings.environment, settings.domain, include_session=False) is None:
        return text(f"❌ No REMEMBERED login for {settings.label} on this computer - the background worker runs without you, "
                    "so it cannot use a session-only login or open the login window.\n"
                    "Say 're-enter credentials' and tick 'Remember on this computer', then add the job again.")
    if job_store.worker_alive() and (problems := _worker_mismatch(job_store.read_status())):
        return text("❌ The background worker runs with different settings than this server, so it would not share locks, "
                    "ledger and history - fix the project .env first:\n- " + "\n- ".join(problems))
    try:
        job = job_store.add(str(folder.resolve()), settings.environment, int(args.get("check_seconds") or settings.worker_check_seconds),
                            domain=settings.domain)
    except ValueError as exc:
        return text(f"⚠️ {exc}. See list_background_jobs.")
    channels = notifier.channels()
    return text(
        f"✅ Background job {job['id']} added on {env_banner()}\n"
        f"📂 {job['folder']} - checked every {job['check_seconds']} s for '{settings.excel_file_name}'\n"
        f"🔒 This job always uses {settings.label} (chosen now); it does not follow later chat selections.\n"
        f"🔔 Notifications: {', '.join(channels) if channels else 'none configured (scripts/configure_notifications.py)'}\n\n"
        f"{_worker_line()}"
    )


async def handle_list_jobs(args: Dict[str, Any]) -> List[TextContent]:
    jobs = job_store.load()
    status = job_store.read_status().get("jobs", {}) if job_store.worker_alive() else {}
    lines = [_worker_line(), ""]
    if not jobs:
        lines.append("No background jobs. Add one with add_background_job.")
    for job in jobs:
        icon = {"prod": "🔴", "stage": "🟢"}.get(job["environment"], "⚪")
        state = "paused" if not job.get("enabled", True) else "active"
        dom = f" / {job['domain']}" if job.get("domain") else ""
        lines.append(f"• {job['id']}  {icon} {job['environment'].upper()}{dom}  [{state}]  {job['folder']}  (every {job['check_seconds']} s)")
        js = status.get(job["id"])
        if js:
            st = js.get("stats") or {}
            busy = " · ⏳ run in progress" if js.get("run_in_progress") else ""
            lines.append(f"    last check {js.get('last_check') or '-'} · runs {st.get('runs', 0)} · "
                         f"submitted {st.get('binders_submitted', 0)} · need attention {st.get('binders_failed', 0)}{busy}")
            for key in ("error", "last_error", "stopped_reason"):
                if js.get(key):
                    lines.append(f"    ⚠️ {js[key]}")
            if js.get("last_run") and js["last_run"].get("results_file"):
                lines.append(f"    last results: {js['last_run']['results_file']}")
    return text("\n".join(lines))


async def handle_update_job(args: Dict[str, Any]) -> List[TextContent]:
    job = job_store.get(str(args["job_id"]))
    if not job:
        return text(f"❌ No background job '{args['job_id']}'. See list_background_jobs.")
    action = args["action"]
    if action == "remove":
        job_store.remove(job["id"])
        return text(f"✅ Job {job['id']} removed. A binder in progress finishes first; files already archived stay archived.")
    if action == "pause":
        if not job.get("enabled", True):
            return text(f"Job {job['id']} is already paused.")
        job_store.update(job["id"], enabled=False)
        return text(f"⏸️ Job {job['id']} paused (the binder in progress, if any, finishes first).")
    if job["environment"] == "prod" and not args.get("confirm_production"):
        return text(f"⛔ Job {job['id']} runs on 🔴 PROD and creates REAL binders. Repeat with confirm_production=true if intended.")
    job_store.update(job["id"], enabled=True)
    return text(f"▶️ Job {job['id']} resumed on {job['environment'].upper()}.\n{_worker_line()}")


async def handle_export(args: Dict[str, Any]) -> List[TextContent]:
    from config import resolve_environment_name

    env_arg = str(args.get("environment") or "ALL").strip()
    env = None if env_arg.upper() == "ALL" else resolve_environment_name(env_arg)
    if env_arg.upper() != "ALL" and env is None:
        return text(f"❌ Unknown environment '{env_arg}'. Use STAGE, PROD or ALL.")
    days = int(args.get("days") or 30)
    binder_rows, run_rows = processor.export_rows(days=days, env=env)
    if not run_rows:
        return text(f"No runs in the last {days} day(s){' for ' + env.upper() if env else ''}.")
    folder = Path(args["destination_folder"]).expanduser() if args.get("destination_folder") else PROJECT_ROOT / "exports"
    folder.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    target = folder / f"SurePrep binder runs {env.upper() if env else 'ALL'} {stamp}.xlsx"
    write_history_export(target, binder_rows, run_rows, {
        "Exported": datetime.now().isoformat(timespec="seconds"), "Window": f"last {days} day(s)",
        "Environment": env.upper() if env else "ALL", "Source": "SurePrep Binder MCP server run history",
        "Note": "Operational record of this server's runs. SurePrep's own API submission log already counts these "
                "submissions - do not add this file to the firm-wide analytics workbook.",
    })
    submitted = sum(r["Submitted"] for r in run_rows)
    attention = sum(r["Need attention"] for r in run_rows)
    return text(f"✅ Exported {len(run_rows)} run(s), {len(binder_rows)} binder row(s) - {submitted} submitted, "
                f"{attention} needing attention.\nFile: {target}")


async def handle_template(args: Dict[str, Any]) -> List[TextContent]:
    folder = Path(args["destination_folder"]).expanduser() if args.get("destination_folder") else current_folder()
    if not folder or not folder.is_dir():
        return text("❌ No valid destination folder.")
    target = folder / "Bulk Binder Creation - V7 template.xlsx"
    write_template(target)
    return text(f"✅ Template written: {target}\nRename it to '{settings.excel_file_name}' once filled in.")


def _status_date(value: Any) -> str:
    """'2026-11-23T13:08:27.134Z' -> '2026-11-23 13:08:27 UTC' (left as given when it is not an ISO date)."""
    if not value:
        return "-"
    raw = str(value)
    try:
        parsed = datetime.fromisoformat(raw.replace("Z", "+00:00"))
    except ValueError:
        return raw
    return parsed.strftime("%Y-%m-%d %H:%M:%S") + (" UTC" if parsed.utcoffset() is not None and not parsed.utcoffset() else "")


async def handle_binder_status(args: Dict[str, Any]) -> List[TextContent]:
    targets: List[tuple] = []  # (binder_id, locator or None)
    source = ""
    if args.get("binder_ids"):
        seen = set()
        for value in args["binder_ids"]:
            try:
                binder_id = int(value)
            except (TypeError, ValueError):
                return text(f"{env_banner()}\n❌ '{value}' is not a binder ID.")
            if binder_id > 0 and binder_id not in seen:
                seen.add(binder_id)
                entry = processor.binder_last_entry(binder_id)
                targets.append((binder_id, entry.get("locator_no") if entry else None))
        source = "the binder IDs given"
    elif args.get("Locator_No"):
        entry = processor.latest_binder_for_locator(str(args["Locator_No"]))
        if not entry:
            return text(f"{env_banner()}\n❌ No binder for Locator_No '{args['Locator_No']}' in this environment's run history. "
                        "Give the binder ID instead.")
        targets.append((int(entry["binder_id"]), entry.get("locator_no")))
        source = f"the latest binder for {entry.get('locator_no')} (run {entry.get('run_id')})"
    else:
        record, entries = processor.latest_run_binders()
        if not record:
            return text(f"{env_banner()}\n❌ No binders in this environment's run history yet. Give binder IDs instead.")
        seen = set()
        for entry in entries:
            binder_id = int(entry["binder_id"])
            if binder_id not in seen:
                seen.add(binder_id)
                targets.append((binder_id, entry.get("locator_no")))
        source = f"every binder of the latest run {record.get('run_id')} ({record.get('finished') or record.get('started')})"
    if not targets:
        return text(f"{env_banner()}\n❌ No binder IDs to check.")

    lines = [env_banner(), f"📋 Binder status read live from SurePrep - {len(targets)} binder{'s' if len(targets) != 1 else ''} ({source})", ""]
    counts: Dict[str, int] = {}
    for binder_id, locator in targets:
        result = await client.get_status(binder_id)
        who = f"{binder_id}" + (f" {locator}" if locator else "")
        if result.success:
            status = str(result.data.get("status") or "?")
            counts[status] = counts.get(status, 0) + 1
            status_id = result.data.get("status_id")
            lines.append(f"• {who}: {status}" + (f" (status {status_id})" if status_id not in (None, "") else "")
                         + f" · since {_status_date(result.data.get('date'))}")
        else:
            counts["could not read"] = counts.get("could not read", 0) + 1
            lines.append(f"• {who}: ❌ {result.message}")
    lines.insert(2, "Totals: " + ", ".join(f"{k}={v}" for k, v in sorted(counts.items())))
    return text("\n".join(lines))


_EMAIL_PATTERN = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def _review_hosts() -> List[str]:
    extra = [h.strip().lower() for h in os.environ.get("SUREPREP_REVIEW_HOSTS", "").split(",") if h.strip()]
    return ["sureprep.com"] + extra


def _trusted_review_url(url: str) -> bool:
    """Only https links on SurePrep's own domain (or hosts added in SUREPREP_REVIEW_HOSTS) are opened."""
    from urllib.parse import urlparse

    try:
        parsed = urlparse(url)
    except ValueError:
        return False
    host = (parsed.hostname or "").lower()
    return parsed.scheme == "https" and any(host == h or host.endswith("." + h) for h in _review_hosts())


def _masked(url: str) -> str:
    from urllib.parse import urlparse

    parsed = urlparse(url)
    return f"{parsed.scheme}://{parsed.hostname}/…"


def open_url(url: str) -> bool:
    """Open a link in the user's default browser (replaceable in tests)."""
    import webbrowser

    try:
        return bool(webbrowser.open(url, new=2))
    except Exception:
        return False


async def handle_review_wizard(args: Dict[str, Any]) -> List[TextContent]:
    binder_id = args.get("Binder_Id")
    locator = None
    if not binder_id and args.get("Locator_No"):
        entry = processor.latest_binder_for_locator(str(args["Locator_No"]))
        if not entry:
            return text(f"{env_banner()}\n❌ No binder for Locator_No '{args['Locator_No']}' in this environment's run history. "
                        "Give the binder ID instead.")
        binder_id, locator = entry["binder_id"], entry.get("locator_no")
    try:
        binder_id = int(binder_id)
    except (TypeError, ValueError):
        return text(f"{env_banner()}\n❌ Which binder? Give its Binder_Id or Locator_No.")
    if binder_id <= 0:
        return text(f"{env_banner()}\n❌ Binder_Id must be a positive number.")
    if locator is None:
        entry = processor.binder_last_entry(binder_id)
        locator = entry.get("locator_no") if entry else None
    email = str(args.get("Email") or os.environ.get("SUREPREP_REVIEWER_EMAIL", "")).strip()
    if not email:
        return text(f"{env_banner()}\n❓ Which reviewer email should the Review Wizard open for? Ask the user for their SurePrep "
                    "user email (or set SUREPREP_REVIEWER_EMAIL in .env). Do not guess it.")
    if not _EMAIL_PATTERN.match(email):
        return text(f"{env_banner()}\n❌ '{email}' does not look like an email address.")

    result = await client.launch_review_wizard(binder_id, email)
    who = f"binder {binder_id}" + (f" ({locator})" if locator else "")
    if not result.success:
        return text(f"{env_banner()}\n❌ Could not start the Review Wizard for {who}: {result.message}")
    url = result.data
    lines = [env_banner()]
    if not _trusted_review_url(url):
        lines.append(f"⚠️ SurePrep returned a Review Wizard link for {who}, but it is not an https link on sureprep.com "
                     f"({_masked(url) if '://' in url else 'unrecognised link'}), so it was NOT opened. "
                     "If this host is expected, add it to SUREPREP_REVIEW_HOSTS in .env.")
        return text("\n".join(lines))
    opened = open_url(url)
    if opened:
        lines.append(f"✅ Review Wizard for {who} opened in your browser (reviewer {email}).")
    else:
        lines.append(f"⚠️ The Review Wizard for {who} is ready, but the browser could not be opened automatically.")
    if args.get("show_link") or not opened:
        lines.append(f"Link (signs you in - do not share it): {url}")
    else:
        lines.append("The link signs you in, so it is not shown here. Ask for the link if you need to copy it.")
    return text("\n".join(lines))


def _open_folder(folder: Path) -> bool:
    try:
        if sys.platform == "win32":
            os.startfile(str(folder))  # type: ignore[attr-defined]
            return True
    except Exception:
        logger.warning("Could not open folder %s", folder)
    return False


async def handle_prepare_chat_upload(args: Dict[str, Any]) -> List[TextContent]:
    root = settings.chat_upload_dir
    try:
        folder = chat_request.new_upload_folder(root, str(args.get("Locator_No") or ""))
    except Exception as exc:
        return text(f"❌ Could not create a folder under {root}: {type(exc).__name__}: {exc}")
    opened = _open_folder(folder) if args.get("open_folder") else False
    return text("\n".join([
        f"📁 Folder for the chat documents: {folder}" + (" (opened in Explorer)" if opened else ""),
        "Save the attached documents into this folder, named <locator_No>_<name> (for ONE binder any name is fine - "
        "the prefix is added automatically). Then call create_binders_from_chat with the pasted details and "
        "documents_folder set to this folder (it previews first; nothing is sent until the user says go).",
        f"(Parent folder, for one-time access approval: {root})",
    ]))


async def handle_binders_from_chat(args: Dict[str, Any]) -> List[TextContent]:
    preview = args.get("preview") is not False
    if not preview and (blocked := production_guard(args)):
        return text(blocked)
    folder = Path(str(args.get("documents_folder") or "")).expanduser()
    if not str(args.get("documents_folder") or "").strip() or not folder.is_dir():
        return text(f"{env_banner()}\n❌ The documents folder '{folder}' does not exist. Call prepare_chat_upload first and "
                    "save the attached documents there.")
    try:
        if args.get("rows"):
            headers, rows = chat_request.rows_from_objects(list(args["rows"]))
        else:
            headers, rows = chat_request.parse_pasted(str(args.get("pasted_text") or ""))
    except ValueError as exc:
        return text(f"{env_banner()}\n❌ {exc}")
    if len(rows) > chat_request.MAX_ROWS:
        return text(f"{env_banner()}\n❌ {len(rows)} binders pasted - at most {chat_request.MAX_ROWS} per chat request. "
                    "Use the drop box with the domain Excel for bigger batches.")

    notes = []
    if len(rows) == 1 and (locator := chat_request.locator_of(rows[0])):
        renamed = chat_request.prefix_for_single_row(folder, locator)
        if renamed:
            notes.append("Documents renamed for this binder: " + "; ".join(renamed))
    if not chat_request.documents_in(folder):
        notes.append(f"⚠️ No documents in {folder} yet - save the attached documents there first.")

    request = folder / chat_request.REQUEST_FILE_NAME
    chat_request.write_request(request, headers, rows)
    key = chat_request.request_key(settings.scope, rows, folder)
    previous = processor.processed_entry(key)

    if preview:
        report = await processor.validate(request, folder, run_options(args))
        lines = [env_banner(), report.summary()] + notes
        if previous:
            lines.append(f"⚠️ This exact request (same details and documents) already created binders in run "
                         f"{previous['run_id']} ({previous['at']}). Running it again would create duplicates.")
        lines.append("Nothing was sent to SurePrep. Reply \"go\" to create, upload and submit"
                     + (" (PROD: explicit confirmation required)." if settings.is_production else "."))
        return text("\n".join(lines))

    if previous and not args.get("allow_repeat"):
        return text(f"{env_banner()}\n⛔ This exact request already created binders in run {previous['run_id']} "
                    f"({previous['at']}). Nothing was sent. Change the details, or ask explicitly to create them again.")
    if processor.lock.locked():
        return text("⏳ Another run (possibly automation) is in progress. Try again in a moment.")
    auth = await client.authenticate()
    if not auth.success:
        return text(f"❌ Not authenticated on {env_banner()}: {auth.message}")
    lock = folder_lock_path(settings.lock_dir, folder)
    if not try_acquire(lock, purpose=f"chat request: {folder}"):
        return text("⏳ This request is being processed right now. Try again shortly.")

    async def locked_run():
        try:
            return await processor.run_bulk(request, folder, trigger="chat", archive=True, allow_reprocess=True,
                                            run_options=run_options(args))
        finally:
            release(lock)

    report = await asyncio.shield(asyncio.ensure_future(locked_run()))
    if any(o.binder_id for o in report.outcomes):
        processor.record_processed(key, report.run_id, request)
    return text("\n".join([report.summary()] + notes))


def _free_name(folder: Path, stem: str) -> Path:
    target = folder / f"{stem}.xlsx"
    n = 2
    while target.exists():
        target = folder / f"{stem} ({n}).xlsx"
        n += 1
    return target


def downloads_folder() -> Path:
    """The user's Downloads folder (follows a OneDrive / IT redirection on Windows); SUREPREP_DOWNLOAD_DIR overrides it."""
    configured = os.environ.get("SUREPREP_DOWNLOAD_DIR", "").strip()
    if configured:
        return Path(configured).expanduser()
    if sys.platform == "win32":
        try:
            import ctypes
            import uuid
            from ctypes import wintypes

            class GUID(ctypes.Structure):
                _fields_ = [("Data1", wintypes.DWORD), ("Data2", wintypes.WORD), ("Data3", wintypes.WORD),
                            ("Data4", ctypes.c_ubyte * 8)]

            raw = uuid.UUID("{374DE290-123F-4565-9164-39C4925E467B}").bytes_le  # FOLDERID_Downloads
            guid = GUID.from_buffer_copy(raw)
            path_ptr = ctypes.c_wchar_p()
            if ctypes.windll.shell32.SHGetKnownFolderPath(ctypes.byref(guid), 0, None, ctypes.byref(path_ptr)) == 0:
                try:
                    return Path(path_ptr.value)
                finally:
                    ctypes.windll.ole32.CoTaskMemFree(path_ptr)
        except Exception:  # pragma: no cover - fall back to the usual location
            pass
    return Path.home() / "Downloads"


def _open_in_default_app(path: Path) -> bool:
    try:
        if sys.platform == "win32":
            os.startfile(str(path))  # type: ignore[attr-defined]
            return True
    except Exception:
        logger.warning("Could not open %s", path.name)
    return False


async def handle_domain_excel(args: Dict[str, Any]) -> List[TextContent]:
    folder = Path(args["destination_folder"]).expanduser() if args.get("destination_folder") else downloads_folder()
    try:
        folder.mkdir(parents=True, exist_ok=True)
    except Exception:
        pass
    if not folder.is_dir():
        return text(f"{env_banner()}\n❌ The folder {folder} does not exist and could not be created - name another folder.")
    lists, error = await lookups.fetch_domain_lists(client, settings)
    if error:
        return text(f"{env_banner()}\n❌ {error}\nNo file was written.")
    where = settings.label.split(" (")[0]
    stem = f"Bulk Binder Creation - {settings.environment.upper()} {settings.domain or 'default'} - template"
    target = _free_name(folder, stem)
    info = {"scope": settings.scope, "label": where, "environment": settings.environment, "domain": settings.domain,
            "base_url": settings.profile.base_url, "created_utc": lists.fetched_utc, "server_version": __version__,
            "excel_name": settings.excel_file_name}
    write_domain_template(target, lists, info)
    drop = current_folder()
    opened = _open_in_default_app(target) if args.get("open_file") else False
    lines = [env_banner(), f"✅ Excel for {where} downloaded to: {target}" + (" (opened in Excel)" if opened else ""),
             f"Drop-downs: {lists.counts()} (read from SurePrep just now).",
             "Templates are shown as <TaxSoftware>-<TaxYear>-<Name>; BinderTypeId can be left blank (taken from the template).",
             f"Next: fill one row per binder, save it as '{settings.excel_file_name}' and put it in the drop folder"
             + (f" ({drop})" if drop else "") + " with the documents, then ask me to process the folder. "
             "The dry run shows each picked name with its ID.",
             f"This file only works while logged in to {where}."]
    if lists.skipped:
        lines.insert(3, f"({lists.skipped} lookup entries with an error code or no name were left out.)")
    empty = [w for w, items in (("service types", lists.service_types), ("office locations", lists.offices),
                                ("templates", lists.templates)) if not items]
    if empty:
        lines.insert(3, f"⚠️ SurePrep returned no {', '.join(empty)} for this domain - type those IDs as numbers.")
    return text("\n".join(lines))


# -------------------------------------------------------------------- main
async def main() -> None:
    # No environment is preselected and automation never resumes on its own:
    # the user chooses the environment in chat every session.
    logger.info("Starting SurePrep MCP Server %s - environments offered: %s", __version__,
                ", ".join(settings.profiles[e].display for e in settings.allowed_environments))
    try:
        async with stdio_server() as (read_stream, write_stream):
            await server.run(read_stream, write_stream, server.create_initialization_options())
    finally:
        scheduler.stop("server shutting down")
        await scheduler.wait_stopped(timeout=60)  # let an in-flight binder finish
        await client.aclose()


if __name__ == "__main__":
    asyncio.run(main())
