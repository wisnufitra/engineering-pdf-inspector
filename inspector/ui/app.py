"""Main application window."""
from __future__ import annotations

import os
import queue
import threading
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from tkinter import filedialog, messagebox, ttk
from typing import Callable, List, Optional

import customtkinter as ctk
import pymupdf
from PIL import Image

from .. import APP_NAME, AUTHOR, COMPANY, __version__
from ..analysis import SORT_OPTIONS, Filters, apply_filters, compute_stats, distinct, parse_page_filter
from ..exporters import export_csv, export_excel, export_word
from ..models import Comment, ScanResult
from ..paths import resource_path
from ..scanner import PasswordRequired, scan_pdf
from ..settings import Settings
from . import theme
from .dialogs import ask_password

try:  # optional: drag & drop support
    from tkinterdnd2 import DND_FILES, TkinterDnD

    class _Root(ctk.CTk, TkinterDnD.DnDWrapper):
        def __init__(self, *args, **kwargs):
            super().__init__(*args, **kwargs)
            self.TkdndVersion = TkinterDnD._require(self)

    HAS_DND = True
except Exception:  # pragma: no cover - depends on the environment
    DND_FILES = None
    HAS_DND = False
    _Root = ctk.CTk

ALL_REVIEWERS, ALL_TYPES, ALL_STATUS = "All reviewers", "All types", "All statuses"
RECENT_LABEL = "🕘  Recent files"
PREVIEW_WIDTH = 300


class InspectorApp(_Root):
    def __init__(self, settings: Optional[Settings] = None):
        self.settings = settings or Settings()
        ctk.set_appearance_mode(self.settings.appearance)
        ctk.set_default_color_theme("blue")
        super().__init__()

        self.title(f"{COMPANY} - {APP_NAME}")
        self._fit_window()
        self.configure(fg_color=theme.APP_BG)

        # ---- state
        self.result: Optional[ScanResult] = None
        self.password: Optional[str] = None
        self.visible: List[Comment] = []
        self.selected: Optional[Comment] = None
        self._events: "queue.Queue[tuple]" = queue.Queue()
        self._cancel = threading.Event()
        self._job = 0
        self._scanning = False
        self._filter_after: Optional[str] = None
        self._preview_token = 0
        self._preview_after: Optional[str] = None
        self._preview_pool = ThreadPoolExecutor(max_workers=1)
        self._preview_image: Optional[ctk.CTkImage] = None
        self._blank_image: Optional[ctk.CTkImage] = None
        self._recent_map: dict = {}

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self._build_sidebar()
        self._build_main()
        self._style_tree()
        self._bind_shortcuts()
        self._enable_dnd()
        self._refresh_recent()
        self._render_empty_state()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(60, self._poll_events)

    def _fit_window(self):
        try:
            scale = ctk.ScalingTracker.get_window_scaling(self)
        except Exception:
            scale = 1.0
        width = min(1360, int(self.winfo_screenwidth() / scale * 0.94))
        height = min(860, int(self.winfo_screenheight() / scale * 0.88))
        self.geometry(f"{width}x{height}+20+10")
        self.minsize(min(1100, width), min(640, height))

    # ================================================================ sidebar
    def _build_sidebar(self):
        sb = ctk.CTkFrame(self, width=250, corner_radius=0, fg_color=theme.SIDEBAR_BG)
        sb.grid(row=0, column=0, sticky="nsew")
        sb.grid_propagate(False)
        sb.grid_columnconfigure(0, weight=1)
        self.sidebar = sb

        self._load_logo(sb)
        ctk.CTkLabel(sb, text="Engineering Dept.", font=(theme.FONT, 12, "bold"),
                     text_color=theme.SIDEBAR_TEXT_MUTED).grid(row=1, column=0, pady=(0, 10))

        self.btn_open = self._side_button(sb, "📂  Open PDF…  (Ctrl+O)", self.open_dialog, 2, "white", theme.PRIMARY)
        self.btn_open.configure(hover_color="#E3ECF7")
        self.recent_menu = ctk.CTkOptionMenu(
            sb, values=["No recent files"], command=self._open_recent, height=32,
            fg_color="#0A3F7E", button_color="#0A3F7E", button_hover_color="#0D4C99",
            dropdown_font=(theme.FONT, 11), font=(theme.FONT, 12), anchor="w")
        self.recent_menu.set(RECENT_LABEL)
        self.recent_menu.grid(row=3, column=0, padx=20, pady=(2, 6), sticky="ew")

        self.btn_cancel = self._side_button(sb, "✖  Cancel scan", self.cancel_scan, 4, theme.DANGER, "white")
        self.btn_cancel.configure(hover_color=theme.DANGER_HOVER)
        self.btn_cancel.grid_remove()
        self.btn_close = self._side_button(sb, "🗑  Close document", self.close_document, 5, "#0A3F7E", "white")
        self.btn_close.configure(hover_color="#0D4C99", state="disabled")

        self._section(sb, "EXPORT REPORT", 6)
        self.btn_excel = self._side_button(sb, "📊  Excel (.xlsx)", lambda: self.export("excel"), 7, theme.SUCCESS, "white")
        self.btn_word = self._side_button(sb, "📝  Word (.docx)", lambda: self.export("word"), 8, theme.WORD_BLUE, "white")
        self.btn_csv = self._side_button(sb, "📄  CSV (.csv)", lambda: self.export("csv"), 9, theme.CSV_GREY, "white")
        for btn, hover in ((self.btn_excel, theme.SUCCESS_HOVER), (self.btn_word, theme.WORD_BLUE_HOVER),
                           (self.btn_csv, theme.CSV_GREY_HOVER)):
            btn.configure(hover_color=hover, state="disabled")
        self.export_filtered = ctk.CTkCheckBox(
            sb, text="Only current filter", text_color="white", font=(theme.FONT, 12),
            fg_color="#4DA3D4", hover_color="#4DA3D4", border_color="#AECFEB")
        self.export_filtered.grid(row=10, column=0, padx=24, pady=(6, 0), sticky="w")

        sb.grid_rowconfigure(11, weight=1)
        self._section(sb, "APPEARANCE", 12)
        self.appearance = ctk.CTkSegmentedButton(
            sb, values=["Light", "Dark", "System"], command=self._set_appearance,
            selected_color="#4DA3D4", selected_hover_color="#4DA3D4",
            unselected_color="#0A3F7E", unselected_hover_color="#0D4C99", font=(theme.FONT, 12))
        self.appearance.set(self.settings.appearance)
        self.appearance.grid(row=13, column=0, padx=20, pady=(2, 10), sticky="ew")

        ctk.CTkLabel(sb, text=f"v{__version__}  •  Developed by\n{AUTHOR}", font=(theme.FONT, 10),
                     text_color=theme.SIDEBAR_TEXT_MUTED).grid(row=14, column=0, pady=(2, 10))

    def _side_button(self, parent, text, command, row, fg, text_color):
        btn = ctk.CTkButton(parent, text=text, command=command, height=38, anchor="w",
                            fg_color=fg, text_color=text_color, font=(theme.FONT, 13, "bold"))
        btn.grid(row=row, column=0, padx=20, pady=3, sticky="ew")
        return btn

    def _section(self, parent, text, row):
        ctk.CTkLabel(parent, text=text, text_color="#7DB8E6", font=(theme.FONT, 10, "bold"),
                     anchor="w").grid(row=row, column=0, padx=25, pady=(12, 0), sticky="w")

    def _load_logo(self, parent):
        holder = ctk.CTkFrame(parent, fg_color="transparent")
        holder.grid(row=0, column=0, padx=20, pady=(18, 6), sticky="ew")
        try:
            img = Image.open(resource_path("assets/logo_yokogawa.png"))
            w, h = img.size
            tw = 190
            th = int(h * tw / w)
            if th > 90:
                th, tw = 90, int(90 * w / h)
            logo = ctk.CTkImage(light_image=img, dark_image=img, size=(tw, th))
            ctk.CTkLabel(holder, text="", image=logo).pack()
        except Exception:
            ctk.CTkLabel(holder, text="YOKOGAWA", font=("Arial Black", 24), text_color="white").pack()

    # ================================================================ main area
    def _build_main(self):
        main = ctk.CTkFrame(self, fg_color=theme.APP_BG, corner_radius=0)
        main.grid(row=0, column=1, sticky="nsew")
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(3, weight=1)
        self.main = main

        head = ctk.CTkFrame(main, fg_color="transparent")
        head.grid(row=0, column=0, sticky="ew", padx=28, pady=(16, 4))
        ctk.CTkLabel(head, text="Inspection Dashboard", font=(theme.FONT, 24, "bold"),
                     text_color=theme.TEXT).pack(anchor="w")
        self.lbl_file = ctk.CTkLabel(head, text="No document loaded", font=(theme.FONT, 13),
                                     text_color=theme.TEXT_MUTED)
        self.lbl_file.pack(anchor="w")

        cards = ctk.CTkFrame(main, fg_color="transparent")
        cards.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 8))
        cards.grid_columnconfigure((0, 1, 2, 3), weight=1, uniform="cards")
        self.stat_total = self._stat_card(cards, 0, "Total entries")
        self.stat_reviewers = self._stat_card(cards, 1, "Reviewers")
        self.stat_top = self._stat_card(cards, 2, "Top reviewer")
        self.stat_page = self._stat_card(cards, 3, "Busiest page")

        bar = ctk.CTkFrame(main, fg_color=theme.CARD_BG, corner_radius=10,
                           border_width=1, border_color=theme.CARD_BORDER)
        bar.grid(row=2, column=0, sticky="ew", padx=28, pady=(4, 10))
        bar.grid_columnconfigure(0, weight=1)
        self.entry_search = ctk.CTkEntry(bar, placeholder_text="🔍 Search comments, reviewers, marked text…  (Ctrl+F)")
        self.entry_search.grid(row=0, column=0, padx=(12, 6), pady=(10, 4), sticky="ew")
        menus = ctk.CTkFrame(bar, fg_color="transparent")
        menus.grid(row=0, column=1, padx=(0, 8), pady=(10, 4))
        self.opt_author = self._filter_menu(menus, 0, [ALL_REVIEWERS], 150)
        self.opt_kind = self._filter_menu(menus, 1, [ALL_TYPES], 130)
        self.opt_status = self._filter_menu(menus, 2, [ALL_STATUS], 125)
        row2 = ctk.CTkFrame(bar, fg_color="transparent")
        row2.grid(row=1, column=0, columnspan=2, sticky="ew", padx=8, pady=(0, 10))
        self.entry_pages = ctk.CTkEntry(row2, width=130, placeholder_text="Pages: 1-3, 7")
        self.entry_pages.pack(side="left", padx=4)
        self.chk_text = ctk.CTkCheckBox(row2, text="Comments only", font=(theme.FONT, 12),
                                        command=self._schedule_filter, checkbox_width=18, checkbox_height=18)
        self.chk_text.pack(side="left", padx=12)
        ctk.CTkLabel(row2, text="Sort by", font=(theme.FONT, 12), text_color=theme.TEXT_MUTED).pack(side="left", padx=(12, 4))
        self.opt_sort = ctk.CTkOptionMenu(row2, values=list(SORT_OPTIONS), width=140,
                                          command=lambda _v: self._schedule_filter(0))
        self.opt_sort.pack(side="left")
        ctk.CTkButton(row2, text="Clear filters  (Esc)", width=120, fg_color="transparent", border_width=1,
                      text_color=theme.TEXT, command=self.clear_filters).pack(side="right", padx=4)
        self.entry_search.bind("<KeyRelease>", lambda _e: self._schedule_filter())
        self.entry_pages.bind("<KeyRelease>", lambda _e: self._schedule_filter())

        body = ctk.CTkFrame(main, fg_color="transparent")
        body.grid(row=3, column=0, sticky="nsew", padx=28, pady=(0, 6))
        body.grid_columnconfigure(0, weight=1)
        body.grid_rowconfigure(0, weight=1)
        self._build_tree(body)
        self._build_detail(body)

        status = ctk.CTkFrame(main, fg_color="transparent", height=28)
        status.grid(row=4, column=0, sticky="ew", padx=28, pady=(0, 10))
        status.grid_columnconfigure(0, weight=1)
        self.lbl_status = ctk.CTkLabel(status, text="Ready.", font=(theme.FONT, 12),
                                       text_color=theme.TEXT_MUTED, anchor="w")
        self.lbl_status.grid(row=0, column=0, sticky="w")
        self.progress = ctk.CTkProgressBar(status, width=220, height=8, progress_color="#4CAF50")
        self.progress.set(0)
        self.progress.grid(row=0, column=1, padx=10)
        self.progress.grid_remove()
        self.lbl_count = ctk.CTkLabel(status, text="", font=(theme.FONT, 12), text_color=theme.TEXT_MUTED)
        self.lbl_count.grid(row=0, column=2)

    def _stat_card(self, parent, col, title):
        card = ctk.CTkFrame(parent, fg_color=theme.CARD_BG, corner_radius=10, height=72,
                            border_width=1, border_color=theme.CARD_BORDER)
        card.grid(row=0, column=col, padx=10, sticky="ew")
        card.pack_propagate(False)
        ctk.CTkLabel(card, text=title, font=(theme.FONT, 12), text_color=theme.TEXT_MUTED).pack(pady=(8, 0))
        value = ctk.CTkLabel(card, text="-", font=(theme.FONT, 24, "bold"), text_color=theme.ACCENT_TEXT)
        value.pack()
        return value

    def _filter_menu(self, parent, col, values, width):
        menu = ctk.CTkOptionMenu(parent, values=values, width=width, dynamic_resizing=False,
                                 command=lambda _v: self._schedule_filter(0))
        menu.grid(row=0, column=col, padx=3)
        return menu

    # ---- tree
    def _build_tree(self, parent):
        frame = ctk.CTkFrame(parent, fg_color=theme.CARD_BG, corner_radius=10,
                             border_width=1, border_color=theme.CARD_BORDER)
        frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(0, weight=1)
        cols = ("no", "page", "author", "kind", "status", "content", "date")
        self.tree = ttk.Treeview(frame, columns=cols, show="headings", selectmode="browse",
                                 style="Insp.Treeview", takefocus=False)
        spec = [("no", "#", 40, "center"), ("page", "Pg", 36, "center"), ("author", "Reviewer", 92, "w"),
                ("kind", "Type", 80, "w"), ("status", "Status", 64, "center"),
                ("content", "Comment", 120, "w"), ("date", "Date", 120, "center")]
        for key, title, width, anchor in spec:
            self.tree.heading(key, text=title, anchor=anchor)
            self.tree.column(key, width=width, minwidth=100 if key == "content" else 34, anchor=anchor, stretch=(key == "content"))
        sb = ctk.CTkScrollbar(frame, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.grid(row=0, column=0, sticky="nsew", padx=(6, 0), pady=6)
        sb.grid(row=0, column=1, sticky="ns", pady=6, padx=(0, 4))
        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        self.tree.bind("<Double-1>", lambda _e: self.copy_selected())
        self.empty_label = ctk.CTkLabel(frame, text="", font=(theme.FONT, 14), text_color=theme.TEXT_MUTED,
                                        justify="center", fg_color=theme.CARD_BG)

    def _style_tree(self):
        mode = ctk.get_appearance_mode()
        pal = theme.TREE["Dark" if mode == "Dark" else "Light"]
        style = ttk.Style(self)
        style.theme_use("clam")
        try:
            scale = ctk.ScalingTracker.get_window_scaling(self)
        except Exception:
            scale = 1.0
        style.configure("Insp.Treeview", background=pal["bg"], fieldbackground=pal["bg"], foreground=pal["fg"],
                        rowheight=int(28 * scale), borderwidth=0, font=(theme.FONT, 10))
        style.layout("Insp.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        style.configure("Insp.Treeview.Heading", background=pal["head_bg"], foreground=pal["head_fg"],
                        font=(theme.FONT, 10, "bold"), relief="flat", padding=(6, 6))
        style.map("Insp.Treeview", background=[("selected", pal["sel"])],
                  foreground=[("selected", pal["fg"])])
        style.map("Insp.Treeview.Heading", background=[("active", pal["head_bg"])])
        self.tree.tag_configure("reply", background=pal["reply_bg"], foreground=pal["muted"])
        self.tree.tag_configure("plain", background=pal["bg"])

    # ---- detail panel
    def _build_detail(self, parent):
        panel = ctk.CTkScrollableFrame(parent, width=PREVIEW_WIDTH + 30, fg_color=theme.CARD_BG,
                                       corner_radius=10, border_width=1, border_color=theme.CARD_BORDER)
        panel.grid(row=0, column=1, sticky="ns")
        self.detail = panel
        self.lbl_d_title = ctk.CTkLabel(panel, text="Select a comment", font=(theme.FONT, 15, "bold"),
                                        text_color=theme.TEXT, anchor="w")
        self.lbl_d_title.pack(fill="x", padx=8, pady=(6, 0))
        self.lbl_d_meta = ctk.CTkLabel(panel, text="", font=(theme.FONT, 11), text_color=theme.TEXT_MUTED,
                                       anchor="w", justify="left", wraplength=PREVIEW_WIDTH)
        self.lbl_d_meta.pack(fill="x", padx=8)
        self.box_excerpt = ctk.CTkTextbox(panel, height=60, font=(theme.FONT, 11, "italic"), wrap="word",
                                          fg_color=("#FFF8DC", "#3A3420"), text_color=theme.TEXT)
        self.box_content = ctk.CTkTextbox(panel, height=84, font=(theme.MONO, 12), wrap="word",
                                          fg_color=("#F5F7FA", "#161B22"), text_color=theme.TEXT)
        self.box_content.pack(fill="x", padx=8, pady=(8, 4))
        self.box_content.configure(state="disabled")
        self.btn_copy = ctk.CTkButton(panel, text="Copy comment", height=30, fg_color=theme.PRIMARY,
                                      hover_color=theme.PRIMARY_HOVER, command=self.copy_selected,
                                      state="disabled")
        self.btn_copy.pack(fill="x", padx=8, pady=(2, 10))
        self.lbl_preview = ctk.CTkLabel(panel, text="Page preview appears here", text_color=theme.TEXT_MUTED,
                                        font=(theme.FONT, 12))
        self.lbl_preview.pack(padx=8, pady=4)

    # ================================================================ events / threads
    def _bind_shortcuts(self):
        self.bind("<Control-o>", lambda _e: self.open_dialog())
        self.bind("<Control-f>", lambda _e: self.entry_search.focus_set())
        self.bind("<Escape>", lambda _e: self.clear_filters())
        self.tree.bind("<Control-c>", lambda _e: self.copy_selected())

    def _enable_dnd(self):
        if not HAS_DND:
            return
        try:
            self.drop_target_register(DND_FILES)
            self.dnd_bind("<<Drop>>", self._on_drop)
        except Exception:
            pass

    def _on_drop(self, event):
        for raw in self.tk.splitlist(event.data):
            if raw.lower().endswith(".pdf") and os.path.isfile(raw):
                self.load_pdf(raw)
                return
        self._set_status("Drop a .pdf file to open it.")

    def _poll_events(self):
        try:
            while True:
                event = self._events.get_nowait()
                if event[1] != self._job:
                    continue                      # stale result of an older scan
                getattr(self, f"_on_{event[0]}")(*event[2:])
        except queue.Empty:
            pass
        self.after(60, self._poll_events)

    # ================================================================ open / scan
    def open_dialog(self):
        if self._scanning:
            return
        path = filedialog.askopenfilename(title="Open PDF", filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")])
        if path:
            self.load_pdf(path)

    def _open_recent(self, label):
        path = self._recent_map.get(label)
        self.recent_menu.set(RECENT_LABEL)
        if path:
            if os.path.exists(path):
                self.load_pdf(path)
            else:
                messagebox.showwarning("File not found", f"This file no longer exists:\n{path}")
                self._refresh_recent(prune=True)

    def _refresh_recent(self, prune=False):
        paths = self.settings.prune_recent() if prune else self.settings.recent
        self._recent_map = {}
        labels = []
        for p in paths:
            label = os.path.basename(p)
            while label in self._recent_map:
                label += " "
            self._recent_map[label] = p
            labels.append(label)
        self.recent_menu.configure(values=labels or ["No recent files"])
        self.recent_menu.set(RECENT_LABEL)

    def load_pdf(self, path: str, password: Optional[str] = None):
        if self._scanning:
            return
        self._job += 1
        job = self._job
        self._cancel = threading.Event()
        self._scanning = True
        self.btn_open.configure(state="disabled")
        self.btn_close.configure(state="disabled")
        self.btn_cancel.grid()
        self.progress.set(0)
        self.progress.grid()
        self.lbl_file.configure(text=f"📄 Scanning {os.path.basename(path)} …", text_color=theme.ACCENT_TEXT)
        self._set_status("Scanning annotations…")
        cancel = self._cancel

        def work():
            try:
                res = scan_pdf(path, password, cancel=cancel,
                               progress=lambda d, t: self._events.put(("progress", job, d, t)))
            except PasswordRequired:
                self._events.put(("password", job, path, password is not None))
            except Exception as exc:
                self._events.put(("error", job, str(exc)))
            else:
                self._events.put(("done", job, res, password))

        threading.Thread(target=work, daemon=True).start()

    def cancel_scan(self):
        self._cancel.set()
        self._set_status("Cancelling…")

    def _end_scan(self):
        self._scanning = False
        self.btn_open.configure(state="normal")
        self.btn_close.configure(state="normal" if self.result else "disabled")
        self.btn_cancel.grid_remove()
        self.progress.grid_remove()

    def _on_progress(self, done, total):
        self.progress.set(done / max(total, 1))
        self._set_status(f"Scanning page {done} of {total}…")

    def _on_password(self, path, was_wrong):
        self._end_scan()
        password = ask_password(self, os.path.basename(path), "Incorrect password." if was_wrong else "")
        if password:
            self.load_pdf(path, password)
        else:
            self._restore_label()
            self._set_status("Open cancelled.")

    def _on_error(self, message):
        self._end_scan()
        self._restore_label()
        self._set_status("Failed to read PDF.")
        messagebox.showerror("Cannot read PDF", message)

    def _on_done(self, result: ScanResult, password):
        self._end_scan()
        if result.cancelled:
            self._restore_label()
            self._set_status("Scan cancelled.")
            return
        self.result, self.password = result, password
        self.selected = None
        self.settings.add_recent(result.path)
        self._refresh_recent()
        self.lbl_file.configure(text=f"📄 {result.filename}  •  {result.page_count} pages",
                                text_color=theme.ACCENT_TEXT)
        self._reset_filter_widgets()
        self._update_stats()
        self._apply_filters()
        self._show_detail(None)
        state = "normal" if result.comments else "disabled"
        for btn in (self.btn_excel, self.btn_word, self.btn_csv):
            btn.configure(state=state)
        self.btn_close.configure(state="normal")
        n = len(result.comments)
        self._set_status(f"Found {n} comment{'s' if n != 1 else ''} in {result.filename}."
                         if n else "No comments or annotations found in this PDF.")

    def _restore_label(self):
        if self.result:
            self.lbl_file.configure(text=f"📄 {self.result.filename}  •  {self.result.page_count} pages")
        else:
            self.lbl_file.configure(text="No document loaded", text_color=theme.TEXT_MUTED)

    def close_document(self):
        if self._scanning:
            return
        self._job += 1
        self.result = None
        self.password = None
        self.visible = []
        self._preview_token += 1
        self._reset_filter_widgets()
        self._update_stats()
        self._fill_tree()
        self._show_detail(None)
        self.lbl_file.configure(text="No document loaded", text_color=theme.TEXT_MUTED)
        for btn in (self.btn_excel, self.btn_word, self.btn_csv, self.btn_close):
            btn.configure(state="disabled")
        self._set_status("Ready.")

    # ================================================================ filtering
    def _reset_filter_widgets(self):
        comments = self.result.comments if self.result else []
        self.opt_author.configure(values=[ALL_REVIEWERS] + distinct(comments, "author"))
        self.opt_kind.configure(values=[ALL_TYPES] + distinct(comments, "kind"))
        self.opt_status.configure(values=[ALL_STATUS] + distinct(comments, "status"))
        self.opt_author.set(ALL_REVIEWERS)
        self.opt_kind.set(ALL_TYPES)
        self.opt_status.set(ALL_STATUS)
        self.opt_sort.set(SORT_OPTIONS[0])
        self.chk_text.deselect()
        for entry in (self.entry_search, self.entry_pages):
            if entry.get():
                entry.delete(0, "end")
        self.focus_set()                       # lets the placeholders show again

    def clear_filters(self):
        if self.result:
            self._reset_filter_widgets()
            self._apply_filters()

    def _schedule_filter(self, delay=220):
        if self._filter_after:
            self.after_cancel(self._filter_after)
        self._filter_after = self.after(delay, self._apply_filters)

    def current_filters(self) -> Filters:
        pages = None
        try:
            pages = parse_page_filter(self.entry_pages.get(), self.result.page_count if self.result else 10 ** 6)
            self.entry_pages.configure(border_color=theme.CARD_BORDER)
        except ValueError:
            self.entry_pages.configure(border_color=theme.DANGER)

        def pick(menu, default):
            return None if menu.get() == default else menu.get()

        return Filters(
            query=self.entry_search.get(), author=pick(self.opt_author, ALL_REVIEWERS),
            kind=pick(self.opt_kind, ALL_TYPES), status=pick(self.opt_status, ALL_STATUS),
            pages=pages, only_with_text=bool(self.chk_text.get()), sort=self.opt_sort.get())

    def _apply_filters(self):
        self._filter_after = None
        if not self.result:
            return
        self.visible = apply_filters(self.result.comments, self.current_filters())
        self._fill_tree()

    def _fill_tree(self):
        self.tree.delete(*self.tree.get_children())
        for c in self.visible:
            first_line = " ".join(c.content.split())
            if c.is_reply:
                first_line = f"↳ {first_line}"
            self.tree.insert("", "end", iid=str(c.no), tags=("reply" if c.is_reply else "plain",), values=(
                c.no, c.page, c.author, c.kind, c.status if c.status != "None" else "", first_line, c.date_text))
        total = len(self.result.comments) if self.result else 0
        self.lbl_count.configure(text=f"Showing {len(self.visible)} of {total}" if total else "")
        self._render_empty_state()
        if self.selected and str(self.selected.no) in self.tree.get_children():
            self.tree.selection_set(str(self.selected.no))
        elif self.selected:
            self._show_detail(None)

    def _render_empty_state(self):
        if self.visible:
            self.empty_label.place_forget()
            return
        if not self.result:
            text = "Ready to scan\n\nOpen a PDF (Ctrl+O)" + (" or drag it here." if HAS_DND else ".")
        elif not self.result.comments:
            text = "This PDF has no comments or annotations."
        else:
            text = "No comments match the current filters."
        self.empty_label.configure(text=text)
        self.empty_label.place(relx=0.5, rely=0.45, anchor="center")

    def _update_stats(self):
        comments = self.result.comments if self.result else []
        s = compute_stats(comments)
        has = bool(comments)
        self.stat_total.configure(text=str(s.total) if has else "-")
        self.stat_reviewers.configure(text=str(s.reviewers) if has else "-")
        name = s.top_reviewer
        self.stat_top.configure(text=(name[:16] + "…" if len(name) > 16 else name) if has else "-")
        self.stat_page.configure(text=f"Pg {s.busiest_page}" if has else "-")

    # ================================================================ detail + preview
    def _on_select(self, _event=None):
        sel = self.tree.selection()
        comment = next((c for c in self.visible if str(c.no) == sel[0]), None) if sel else None
        if comment is not None:
            self._show_detail(comment)

    def _show_detail(self, c: Optional[Comment]):
        self.selected = c
        self.box_content.configure(state="normal")
        self.box_content.delete("1.0", "end")
        if c is None:
            self.lbl_d_title.configure(text="Select a comment")
            self.lbl_d_meta.configure(text="")
            self.box_excerpt.pack_forget()
            self.box_content.configure(state="disabled")
            self.btn_copy.configure(state="disabled")
            self._preview_token += 1
            self._set_preview(None, "Page preview appears here")
            return
        title = f"#{c.no} · Page {c.page}" + (f" · reply to #{c.reply_to}" if c.is_reply else "")
        self.lbl_d_title.configure(text=title)
        status = f" · {c.status}" if c.status != "None" else ""
        self.lbl_d_meta.configure(text=f"{c.author} · {c.kind}{status}\n{c.date_text}")
        if c.excerpt:
            self.box_excerpt.configure(state="normal")
            self.box_excerpt.delete("1.0", "end")
            self.box_excerpt.insert("1.0", f"“{c.excerpt}”")
            self.box_excerpt.configure(state="disabled", height=min(100, 30 + 16 * (len(c.excerpt) // 45)))
            self.box_excerpt.pack(fill="x", padx=8, pady=(6, 0), before=self.box_content)
        else:
            self.box_excerpt.pack_forget()
        self.box_content.insert("1.0", c.content)
        self.box_content.configure(state="disabled")
        self.btn_copy.configure(state="normal")
        if self._preview_after:
            self.after_cancel(self._preview_after)   # debounce while arrowing through rows
        self._preview_after = self.after(180, lambda: self._request_preview(c))

    def _request_preview(self, c: Comment):
        if not self.result:
            return
        self._preview_token += 1
        token, job = self._preview_token, self._job
        path, password = self.result.path, self.password
        self._set_preview(None, "Rendering page…")

        def render():
            try:
                img = render_page(path, password, c.page, c.rect)
                self._events.put(("preview", job, token, img, ""))
            except Exception as exc:
                self._events.put(("preview", job, token, None, str(exc)))

        self._preview_pool.submit(render)

    def _on_preview(self, token, img: Optional[Image.Image], error: str):
        if token != self._preview_token:
            return
        if img is None:
            self._set_preview(None, f"Preview unavailable\n{error}"[:120])
            return
        h = int(PREVIEW_WIDTH * img.height / img.width)
        self._set_preview(ctk.CTkImage(light_image=img, dark_image=img, size=(PREVIEW_WIDTH, h)), "")

    def _set_preview(self, image: Optional[ctk.CTkImage], text: str):
        # CTkLabel breaks when its image is set to None / garbage collected, so a
        # permanent 1x1 transparent image stands in for "no preview".
        if self._blank_image is None:
            self._blank_image = ctk.CTkImage(Image.new("RGBA", (1, 1), (0, 0, 0, 0)), size=(1, 1))
        shown = image or self._blank_image
        self.lbl_preview.configure(image=shown, text=text)
        self._preview_image = image

    def copy_selected(self):
        c = self.selected
        if not c:
            return
        self.clipboard_clear()
        self.clipboard_append(f"[Page {c.page}] {c.author} ({c.kind}): {c.content}")
        self._set_status(f"Copied comment #{c.no} to clipboard.")

    # ================================================================ export
    def export(self, kind: str):
        if not self.result or not self.result.comments:
            return
        rows = self.visible if self.export_filtered.get() else self.result.comments
        if not rows:
            messagebox.showinfo("Nothing to export", "The current filter has no rows.")
            return
        ext = {"excel": ".xlsx", "word": ".docx", "csv": ".csv"}[kind]
        label = {"excel": "Excel workbook", "word": "Word document", "csv": "CSV file"}[kind]
        stem = os.path.splitext(self.result.filename)[0]
        path = filedialog.asksaveasfilename(
            title=f"Export {label}", defaultextension=ext,
            initialfile=f"Review_{stem}_{datetime.now():%Y%m%d}{ext}", filetypes=[(label, f"*{ext}")])
        if not path:
            return
        writer: Callable[[], None]
        if kind == "excel":
            writer = lambda: export_excel(self.result, rows, path)
        elif kind == "word":
            writer = lambda: export_word(self.result, rows, path)
        else:
            writer = lambda: export_csv(rows, path)
        try:
            writer()
        except PermissionError:
            messagebox.showerror("Export failed", "Cannot write the file. Is it open in another program?")
            return
        except Exception as exc:
            messagebox.showerror("Export failed", str(exc))
            return
        self._set_status(f"Exported {len(rows)} rows to {os.path.basename(path)}")
        if messagebox.askyesno("Export complete", f"Saved {len(rows)} rows.\n\nOpen the file now?"):
            try:
                os.startfile(path)  # type: ignore[attr-defined]  # Windows only
            except Exception:
                pass

    # ================================================================ misc
    def _set_appearance(self, mode: str):
        ctk.set_appearance_mode(mode)
        self.settings.appearance = mode
        self.after(50, self._style_tree)

    def _set_status(self, text: str):
        self.lbl_status.configure(text=text)

    def _on_close(self):
        self._cancel.set()
        self._preview_pool.shutdown(wait=False, cancel_futures=True)
        self.destroy()


def render_page(path: str, password: Optional[str], page_number: int, rect) -> Image.Image:
    """Render one PDF page to a PIL image, outlining the comment's rectangle."""
    doc = pymupdf.open(path)
    try:
        if doc.needs_pass and not doc.authenticate(password or ""):
            raise RuntimeError("Password required")
        page = doc[page_number - 1]
        if rect:
            try:
                target = pymupdf.Rect(rect) + (-4, -4, 4, 4)
                page.draw_rect(target, color=(0.9, 0.1, 0.1), width=2)
            except Exception:
                pass
        zoom = max(0.2, min(3.0, (PREVIEW_WIDTH * 2) / max(page.rect.width, 1)))
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
        return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    finally:
        doc.close()
