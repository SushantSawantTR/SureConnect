"""
Pop-up window on the user's own screen asking for the SurePrep Client ID and Secret.

Used when the chosen environment/domain has no login yet, or when the user asks
to re-enter it. The secret is typed into this local window only - it never goes
through the Claude chat. Optional "Remember on this computer" saves it to Windows
Credential Manager.

The window runs in its own thread (tkinter, part of the standard Windows Python
install), stays on top, and closes itself after `timeout` seconds.
"""

from __future__ import annotations

import logging
import threading
from dataclasses import dataclass
from typing import Optional

logger = logging.getLogger(__name__)


@dataclass
class PromptResult:
    client_id: str
    client_secret: str
    domain: str
    remember: bool


class PromptUnavailable(RuntimeError):
    """No window could be shown (no display / tkinter missing)."""


def prompt_credentials(environment_display: str, domain: str = "", timeout: float = 300,
                       saved_domains: Optional[list] = None) -> Optional[PromptResult]:
    """Blocking. Returns the entered values, or None if the user cancelled / timed out."""
    try:
        import tkinter as tk
        from tkinter import ttk
    except Exception as exc:  # pragma: no cover - depends on the Python install
        raise PromptUnavailable(f"tkinter is not available ({exc})") from exc

    result: dict = {}

    def build_and_run() -> None:
        try:
            root = tk.Tk()
        except Exception as exc:  # no display
            result["error"] = str(exc)
            return
        root.title(f"SurePrep login - {environment_display}")
        root.resizable(False, False)
        root.attributes("-topmost", True)
        frame = ttk.Frame(root, padding=16)
        frame.grid()

        ttk.Label(frame, text=f"SurePrep {environment_display} - API login", font=("Segoe UI", 11, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 6))
        ttk.Label(frame, text="From FileRoom > Admin > API > App Management (this environment's FileRoom).",
                  foreground="#555").grid(row=1, column=0, columnspan=2, sticky="w", pady=(0, 10))

        domain_var = tk.StringVar(value=domain)
        id_var, secret_var = tk.StringVar(), tk.StringVar()
        remember_var = tk.BooleanVar(value=False)

        ttk.Label(frame, text="Domain / firm (optional):").grid(row=2, column=0, sticky="w", pady=3)
        domain_entry = ttk.Entry(frame, textvariable=domain_var, width=42)
        domain_entry.grid(row=2, column=1, pady=3)
        ttk.Label(frame, text="Client ID:").grid(row=3, column=0, sticky="w", pady=3)
        id_entry = ttk.Entry(frame, textvariable=id_var, width=42)
        id_entry.grid(row=3, column=1, pady=3)
        ttk.Label(frame, text="Client Secret:").grid(row=4, column=0, sticky="w", pady=3)
        ttk.Entry(frame, textvariable=secret_var, width=42, show="•").grid(row=4, column=1, pady=3)
        ttk.Checkbutton(frame, text="Remember on this computer (Windows Credential Manager)",
                        variable=remember_var).grid(row=5, column=0, columnspan=2, sticky="w", pady=(8, 2))
        if saved_domains:
            ttk.Label(frame, text="Already remembered: " + ", ".join(saved_domains), foreground="#555").grid(
                row=6, column=0, columnspan=2, sticky="w")
        message = ttk.Label(frame, text="", foreground="#C00000")
        message.grid(row=7, column=0, columnspan=2, sticky="w", pady=(6, 0))

        def ok(_event=None) -> None:
            if not id_var.get().strip() or not secret_var.get().strip():
                message.config(text="Client ID and Client Secret are both required.")
                return
            result["value"] = PromptResult(id_var.get().strip(), secret_var.get().strip(),
                                           domain_var.get().strip(), bool(remember_var.get()))
            root.destroy()

        def cancel(_event=None) -> None:
            root.destroy()

        buttons = ttk.Frame(frame)
        buttons.grid(row=8, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(buttons, text="Cancel", command=cancel).grid(row=0, column=0, padx=4)
        ttk.Button(buttons, text="Log in", command=ok).grid(row=0, column=1)
        root.bind("<Return>", ok)
        root.bind("<Escape>", cancel)
        root.protocol("WM_DELETE_WINDOW", cancel)
        root.after(int(timeout * 1000), cancel)

        root.update_idletasks()  # centre on screen and bring to front
        w, h = root.winfo_width(), root.winfo_height()
        root.geometry(f"+{(root.winfo_screenwidth() - w) // 2}+{(root.winfo_screenheight() - h) // 3}")
        root.lift()
        root.focus_force()
        (id_entry if domain or not saved_domains else domain_entry).focus_set()
        root.mainloop()

    thread = threading.Thread(target=build_and_run, name="sureprep-credential-prompt", daemon=True)
    thread.start()
    thread.join(timeout + 5)
    if "error" in result:
        raise PromptUnavailable(f"Could not open the login window: {result['error']}")
    return result.get("value")
