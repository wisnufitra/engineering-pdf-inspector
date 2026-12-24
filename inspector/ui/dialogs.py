"""Small modal dialogs."""
from __future__ import annotations

from typing import Optional

import customtkinter as ctk

from . import theme


class PasswordDialog(ctk.CTkToplevel):
    """Ask for a PDF password (input is masked). ``result`` is None if cancelled."""

    def __init__(self, parent, filename: str, error: str = ""):
        super().__init__(parent)
        self.title("Password required")
        self.resizable(False, False)
        self.result: Optional[str] = None
        self.transient(parent)

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(padx=24, pady=20)
        ctk.CTkLabel(body, text="🔒 This PDF is password protected",
                     font=(theme.FONT, 15, "bold")).pack(anchor="w")
        ctk.CTkLabel(body, text=filename, font=(theme.FONT, 12),
                     text_color=theme.TEXT_MUTED).pack(anchor="w", pady=(2, 10))
        self.entry = ctk.CTkEntry(body, show="•", width=300, placeholder_text="Password")
        self.entry.pack()
        self.error_label = ctk.CTkLabel(body, text=error, text_color=theme.DANGER,
                                        font=(theme.FONT, 11))
        self.error_label.pack(anchor="w", pady=(4, 0))

        buttons = ctk.CTkFrame(body, fg_color="transparent")
        buttons.pack(fill="x", pady=(10, 0))
        ctk.CTkButton(buttons, text="Open", width=100, fg_color=theme.PRIMARY,
                      hover_color=theme.PRIMARY_HOVER, command=self._ok).pack(side="right")
        ctk.CTkButton(buttons, text="Cancel", width=100, fg_color="transparent", border_width=1,
                      text_color=theme.TEXT, command=self._cancel).pack(side="right", padx=8)

        self.bind("<Return>", lambda _e: self._ok())
        self.bind("<Escape>", lambda _e: self._cancel())
        self.protocol("WM_DELETE_WINDOW", self._cancel)
        self.after(120, self._take_focus)

    def _take_focus(self):
        self.grab_set()
        self.entry.focus_set()

    def _ok(self):
        value = self.entry.get()
        if not value:
            self.error_label.configure(text="Please enter the password.")
            return
        self.result = value
        self.destroy()

    def _cancel(self):
        self.result = None
        self.destroy()


def ask_password(parent, filename: str, error: str = "") -> Optional[str]:
    dialog = PasswordDialog(parent, filename, error)
    parent.wait_window(dialog)
    return dialog.result
