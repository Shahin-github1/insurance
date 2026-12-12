import os
import sys
import re
import queue
import threading
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText
import openpyxl

# Resolve sibling modules & Mdcapture cleanly for both script and frozen PyInstaller EXE
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
    PROJECT_ROOT = BASE_DIR
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    PROJECT_ROOT = os.path.dirname(BASE_DIR)
    MD_DIR = os.path.join(PROJECT_ROOT, "Mdcapture")
    for p in (BASE_DIR, MD_DIR):
        if os.path.exists(p) and p not in sys.path:
            sys.path.insert(0, p)

from pipeline import (
    run_pipeline,
    _find_file,
    DEFAULT_INPUT,
    DEFAULT_OUTPUT,
    MAPPER_FILE,
    INSTRUMENT_MASTER_FILE,
    COMPANY_MASTER_FILE,
    NATURE_MAPPING_FILE,
)
from matcher import create_empty_mapper
from capture_md_pipeline import run_md_pipeline

MONTHS_LIST = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December",
]

STRICTNESS_OPTIONS = {
    "88% - Standard Fuzzy (Recommended)": 0.88,
    "93% - Strict Fuzzy": 0.93,
    "100% - Exact & Mapper Only (No Fuzzy)": 1.01,
}

ICICI_SOURCE_MODES = {
    "Use Cached ICICI JSON File": "cached",
    "Live Scrape from ICICI Portal (Internet)": "live",
}


def _enable_high_dpi():
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


def _open_path(path: str):
    if not path or not os.path.exists(path):
        messagebox.showwarning("Not Found", f"Path does not exist:\n{path}")
        return
    try:
        if sys.platform == "win32":
            os.startfile(path)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception as e:
        messagebox.showerror("Open Error", f"Could not open path:\n{e}")


def _resolve_md_default(rel_in_md: str):
    for cand in [
        os.path.join(BASE_DIR, rel_in_md),
        os.path.join(PROJECT_ROOT, "Mdcapture", rel_in_md),
        os.path.join(PROJECT_ROOT, rel_in_md),
    ]:
        if os.path.exists(cand):
            return cand
    return ""


class _QueueWriter:
    def __init__(self, log_queue: queue.Queue, target_tab: str):
        self.log_queue = log_queue
        self.target_tab = target_tab

    def write(self, msg: str):
        if msg:
            self.log_queue.put(("log", (self.target_tab, msg)))

    def flush(self):
        pass


class InsuranceProcessorApp:
    BG = "#F4F6F9"
    CARD_BG = "#FFFFFF"
    NAVY = "#1F497D"
    NAVY_DARK = "#143154"
    TEXT = "#1E293B"
    MUTED = "#64748B"
    BORDER = "#CBD5E1"
    OK_BG = "#DCFCE7"
    OK_FG = "#166534"
    WARN_BG = "#FEF3C7"
    WARN_FG = "#92400E"
    ERR_BG = "#FEE2E2"
    ERR_FG = "#991B1B"

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Pension & Insurance Portfolio + MD Capture Suite")
        self.root.geometry("1100x840")
        self.root.minsize(960, 720)
        self.root.configure(bg=self.BG)

        self.log_queue = queue.Queue()
        self.is_running = False

        # --- TAB 1 VARIABLES (Portfolio Holdings Processing) ---
        self.var_input = tk.StringVar(value=DEFAULT_INPUT if os.path.exists(DEFAULT_INPUT) else "")
        self.var_output = tk.StringVar(value=DEFAULT_OUTPUT if os.path.exists(DEFAULT_INPUT) else "")
        self.var_sheet = tk.StringVar(value="Sheet1")
        self.var_strictness = tk.StringVar(value="88% - Standard Fuzzy (Recommended)")
        self.var_opt_gate = tk.BooleanVar(value=True)
        self.var_opt_rules = tk.BooleanVar(value=True)
        self.var_opt_pending = tk.BooleanVar(value=True)

        self.var_mapper = tk.StringVar(value=MAPPER_FILE)
        self.var_im = tk.StringVar(value=INSTRUMENT_MASTER_FILE)
        self.var_cm = tk.StringVar(value=COMPANY_MASTER_FILE)
        self.var_nm = tk.StringVar(value=NATURE_MAPPING_FILE)

        self.kpi_rows = tk.StringVar(value="—")
        self.kpi_rows_sub = tk.StringVar(value="Waiting for run")
        self.kpi_match = tk.StringVar(value="—")
        self.kpi_match_sub = tk.StringVar(value="Approved / Review / Pending")
        self.kpi_qc = tk.StringVar(value="—")
        self.kpi_qc_sub = tk.StringVar(value="99% - 101% Corpus Check")
        self.kpi_sov = tk.StringVar(value="—")
        self.kpi_sov_sub = tk.StringVar(value="Gilt, SDL & T Bill")
        self.var_pending_badge = tk.StringVar(value="Checking mapper...")
        self.status_labels = {}

        # --- TAB 2 VARIABLES (Modified Duration Capture) ---
        default_md_in = _resolve_md_default("Fund List_MD_October.xlsx") or _resolve_md_default("Fund List_MD_sep (1).xlsx")
        default_fs_dir = _find_file("Factsheet", "Factsheet")
        if not os.path.exists(default_fs_dir):
            default_fs_dir = ""
        self.var_md_input = tk.StringVar(value=default_md_in)
        self.var_md_prev = tk.StringVar(value="Auto-Detect Latest")
        self.var_md_target = tk.StringVar(value="November")
        self.var_md_factsheet = tk.StringVar(value=default_fs_dir)
        self.var_md_output = tk.StringVar(
            value=os.path.join(os.path.dirname(default_md_in), "Fund List_MD_November.xlsx") if default_md_in else "Fund List_MD_November.xlsx"
        )
        self.var_md_icici_mode = tk.StringVar(value="Use Cached ICICI JSON File")
        self.var_md_icici_json = tk.StringVar(value=_resolve_md_default("icici_october_md_results.json"))
        self.var_md_icici_disc = tk.StringVar(value=_resolve_md_default("icici_discovered_funds.json"))
        self.var_md_skip_star = tk.BooleanVar(value=True)
        self.var_md_filter_prev = tk.BooleanVar(value=True)

        self.md_kpi_total = tk.StringVar(value="—")
        self.md_kpi_total_sub = tk.StringVar(value="Filtered active funds")
        self.md_kpi_pop = tk.StringVar(value="—")
        self.md_kpi_pop_sub = tk.StringVar(value="Extracted values")
        self.md_kpi_blank = tk.StringVar(value="—")
        self.md_kpi_blank_sub = tk.StringVar(value="Skipped / Unreleased")
        self.md_kpi_icici = tk.StringVar(value="—")
        self.md_kpi_icici_sub = tk.StringVar(value="Portal / Cached")

        self._configure_styles()
        self._build_ui()
        self._refresh_master_statuses()
        self._inspect_portfolio_sheets()
        self._inspect_md_columns()
        self.root.after(100, self._poll_queue)

    def _configure_styles(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TFrame", background=self.BG)
        style.configure("TNotebook", background=self.BG, borderwidth=0)
        style.configure("TNotebook.Tab", font=("Segoe UI", 10, "bold"), padding=(16, 8), background="#E2E8F0", foreground=self.TEXT)
        style.map("TNotebook.Tab", background=[("selected", self.NAVY)], foreground=[("selected", "#FFFFFF")])
        style.configure("Primary.TButton", font=("Segoe UI", 9, "bold"), padding=(14, 7), background=self.NAVY, foreground="#FFFFFF")
        style.map("Primary.TButton", background=[("active", self.NAVY_DARK), ("disabled", "#94A3B8")])
        style.configure("Secondary.TButton", font=("Segoe UI", 9), padding=(10, 6))
        style.configure("Horizontal.TProgressbar", troughcolor="#E2E8F0", background=self.NAVY, thickness=8)

    def _build_ui(self):
        header = tk.Frame(self.root, bg=self.NAVY, height=62)
        header.pack(fill="x", side="top")
        header.pack_propagate(False)
        tk.Label(
            header,
            text="Pension & Insurance Analytics Suite",
            bg=self.NAVY,
            fg="#FFFFFF",
            font=("Segoe UI", 14, "bold"),
        ).pack(anchor="w", padx=20, pady=(9, 0))
        tk.Label(
            header,
            text="Module 1: Portfolio Holdings Lookup, Rules & QC   |   Module 2: Modified Duration (MD) Extraction & ICICI Scraper",
            bg=self.NAVY,
            fg="#CBD5E1",
            font=("Segoe UI", 9),
        ).pack(anchor="w", padx=20, pady=(0, 8))

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=12, pady=(8, 12))

        self.tab_portfolio = tk.Frame(self.notebook, bg=self.BG)
        self.tab_md = tk.Frame(self.notebook, bg=self.BG)
        self.notebook.add(self.tab_portfolio, text="  1. Portfolio Holdings Processing  ")
        self.notebook.add(self.tab_md, text="  2. Modified Duration (MD) Capture  ")

        self._build_portfolio_tab(self.tab_portfolio)
        self._build_md_tab(self.tab_md)

    # =========================================================================
    # TAB 1: PORTFOLIO HOLDINGS PROCESSING
    # =========================================================================
    def _build_portfolio_tab(self, parent):
        container = tk.Frame(parent, bg=self.BG)
        container.pack(fill="both", expand=True, padx=8, pady=8)

        # Card 1: Input, Output & Options
        card_io = tk.Frame(container, bg=self.CARD_BG, highlightbackground=self.BORDER, highlightthickness=1)
        card_io.pack(fill="x", pady=(0, 8))
        io = tk.Frame(card_io, bg=self.CARD_BG)
        io.pack(fill="x", padx=14, pady=10)
        io.columnconfigure(1, weight=1)

        tk.Label(io, text="1. Portfolio File & Processing Options", bg=self.CARD_BG, fg=self.NAVY, font=("Segoe UI", 10, "bold")).grid(
            row=0, column=0, columnspan=4, sticky="w", pady=(0, 6)
        )
        self._add_file_row(io, 1, "Input Portfolio (.xlsx):", self.var_input, self._browse_input)
        self._add_file_row(io, 2, "Output File (.xlsx):", self.var_output, self._browse_output)

        # Dropdown row (Sheet + Fuzzy Strictness)
        dd_row = tk.Frame(io, bg=self.CARD_BG)
        dd_row.grid(row=3, column=0, columnspan=4, sticky="ew", pady=(6, 2))
        tk.Label(dd_row, text="Sheet Name:", bg=self.CARD_BG, fg=self.TEXT, font=("Segoe UI", 9), width=20, anchor="w").pack(side="left")
        self.cmb_sheet = ttk.Combobox(dd_row, textvariable=self.var_sheet, state="readonly", width=18, font=("Segoe UI", 9))
        self.cmb_sheet.pack(side="left", padx=(6, 18))

        tk.Label(dd_row, text="Match Strictness:", bg=self.CARD_BG, fg=self.TEXT, font=("Segoe UI", 9)).pack(side="left", padx=(0, 6))
        self.cmb_strict = ttk.Combobox(
            dd_row, textvariable=self.var_strictness, values=list(STRICTNESS_OPTIONS.keys()), state="readonly", width=34, font=("Segoe UI", 9)
        )
        self.cmb_strict.pack(side="left")

        # Checkboxes row
        chk_row = tk.Frame(io, bg=self.CARD_BG)
        chk_row.grid(row=4, column=0, columnspan=4, sticky="w", pady=(6, 0))
        tk.Checkbutton(chk_row, text="99%–101% Corpus Gate & Highlight", variable=self.var_opt_gate, bg=self.CARD_BG, font=("Segoe UI", 9)).pack(side="left", padx=(0, 14))
        tk.Checkbutton(chk_row, text="Post-Lookup Rules (Bond/Gilt/SDL/NCD/CD/CP/TBill/MFEquity/Sovereign)", variable=self.var_opt_rules, bg=self.CARD_BG, font=("Segoe UI", 9)).pack(side="left", padx=(0, 14))
        tk.Checkbutton(chk_row, text="Log Pending to Mapper", variable=self.var_opt_pending, bg=self.CARD_BG, font=("Segoe UI", 9)).pack(side="left")

        # Card 2: Masters
        card_m = tk.Frame(container, bg=self.CARD_BG, highlightbackground=self.BORDER, highlightthickness=1)
        card_m.pack(fill="x", pady=(0, 8))
        m = tk.Frame(card_m, bg=self.CARD_BG)
        m.pack(fill="x", padx=14, pady=8)
        m.columnconfigure(1, weight=1)

        hdr = tk.Frame(m, bg=self.CARD_BG)
        hdr.grid(row=0, column=0, columnspan=4, sticky="ew", pady=(0, 4))
        tk.Label(hdr, text="2. Master Files", bg=self.CARD_BG, fg=self.NAVY, font=("Segoe UI", 10, "bold")).pack(side="left")
        self.lbl_pending = tk.Label(hdr, textvariable=self.var_pending_badge, bg=self.WARN_BG, fg=self.WARN_FG, font=("Segoe UI", 8, "bold"), padx=8, pady=2)
        self.lbl_pending.pack(side="right")

        self._add_master_row(m, 1, "Company Mapper:", self.var_mapper, "mapper")
        self._add_master_row(m, 2, "Instrument Master:", self.var_im, "im")
        self._add_master_row(m, 3, "Company Master:", self.var_cm, "cm")
        self._add_master_row(m, 4, "Nature Mapping:", self.var_nm, "nm")

        # Action Bar
        bar = tk.Frame(container, bg=self.BG)
        bar.pack(fill="x", pady=(0, 8))
        self.btn_run = ttk.Button(bar, text="▶  Run Pipeline", style="Primary.TButton", command=self._on_run_portfolio)
        self.btn_run.pack(side="left", padx=(0, 8))
        self.btn_verify = ttk.Button(bar, text="✓  Verify Output", style="Secondary.TButton", command=self._on_verify_portfolio)
        self.btn_verify.pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="📂  Open Output", style="Secondary.TButton", command=lambda: _open_path(self.var_output.get())).pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="📝  Open Mapper", style="Secondary.TButton", command=self._on_open_mapper).pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="📖  Operations Guide", style="Secondary.TButton", command=self._on_open_guide).pack(side="left")
        self.progress1 = ttk.Progressbar(bar, mode="indeterminate", length=160)
        self.progress1.pack(side="right")

        # KPI Cards
        kpi = tk.Frame(container, bg=self.BG)
        kpi.pack(fill="x", pady=(0, 8))
        for i in range(4):
            kpi.columnconfigure(i, weight=1)
        self._add_kpi_card(kpi, 0, "ROWS PROCESSED", self.kpi_rows, self.kpi_rows_sub)
        self._add_kpi_card(kpi, 1, "MATCH RATE", self.kpi_match, self.kpi_match_sub)
        self._add_kpi_card(kpi, 2, "FUNDS QC (99%–101%)", self.kpi_qc, self.kpi_qc_sub)
        self._add_kpi_card(kpi, 3, "SOVEREIGN RATED", self.kpi_sov, self.kpi_sov_sub)

        # Log Console
        self.txt_log1 = self._add_log_console(container, "Portfolio Execution & Verification Log")

    # =========================================================================
    # TAB 2: MODIFIED DURATION (MD) CAPTURE
    # =========================================================================
    def _build_md_tab(self, parent):
        container = tk.Frame(parent, bg=self.BG)
        container.pack(fill="both", expand=True, padx=8, pady=8)

        # Card 1: Files & Month Dropdowns
        card_io = tk.Frame(container, bg=self.CARD_BG, highlightbackground=self.BORDER, highlightthickness=1)
        card_io.pack(fill="x", pady=(0, 8))
        io = tk.Frame(card_io, bg=self.CARD_BG)
        io.pack(fill="x", padx=14, pady=10)
        io.columnconfigure(1, weight=1)

        tk.Label(io, text="1. Modified Duration Inputs, Folders & Month Selection", bg=self.CARD_BG, fg=self.NAVY, font=("Segoe UI", 10, "bold")).grid(
            row=0, column=0, columnspan=4, sticky="w", pady=(0, 6)
        )
        self._add_file_row(io, 1, "Base MD Excel (.xlsx):", self.var_md_input, self._browse_md_input)
        self._add_file_row(io, 2, "Factsheet Folder:", self.var_md_factsheet, self._browse_md_factsheet_dir)
        self._add_file_row(io, 3, "Output MD Excel (.xlsx):", self.var_md_output, self._browse_md_output)

        # Month Dropdowns Row
        dd_row = tk.Frame(io, bg=self.CARD_BG)
        dd_row.grid(row=4, column=0, columnspan=4, sticky="ew", pady=(6, 2))
        tk.Label(dd_row, text="Prev Month Column:", bg=self.CARD_BG, fg=self.TEXT, font=("Segoe UI", 9), width=20, anchor="w").pack(side="left")
        self.cmb_md_prev = ttk.Combobox(dd_row, textvariable=self.var_md_prev, state="readonly", width=24, font=("Segoe UI", 9))
        self.cmb_md_prev.pack(side="left", padx=(6, 18))

        tk.Label(dd_row, text="Target Month:", bg=self.CARD_BG, fg=self.TEXT, font=("Segoe UI", 9)).pack(side="left", padx=(0, 6))
        self.cmb_md_target = ttk.Combobox(dd_row, textvariable=self.var_md_target, values=MONTHS_LIST, state="readonly", width=16, font=("Segoe UI", 9))
        self.cmb_md_target.pack(side="left")
        self.cmb_md_target.bind("<<ComboboxSelected>>", lambda _e: self._sync_md_output_name())

        # Card 2: ICICI & Extraction Options
        card_opt = tk.Frame(container, bg=self.CARD_BG, highlightbackground=self.BORDER, highlightthickness=1)
        card_opt.pack(fill="x", pady=(0, 8))
        opt = tk.Frame(card_opt, bg=self.CARD_BG)
        opt.pack(fill="x", padx=14, pady=8)
        opt.columnconfigure(1, weight=1)

        tk.Label(opt, text="2. ICICI Portal & Extraction Settings", bg=self.CARD_BG, fg=self.NAVY, font=("Segoe UI", 10, "bold")).grid(
            row=0, column=0, columnspan=4, sticky="w", pady=(0, 4)
        )
        src_row = tk.Frame(opt, bg=self.CARD_BG)
        src_row.grid(row=1, column=0, columnspan=4, sticky="ew", pady=3)
        tk.Label(src_row, text="ICICI Data Source:", bg=self.CARD_BG, fg=self.TEXT, font=("Segoe UI", 9), width=20, anchor="w").pack(side="left")
        self.cmb_icici_mode = ttk.Combobox(
            src_row, textvariable=self.var_md_icici_mode, values=list(ICICI_SOURCE_MODES.keys()), state="readonly", width=38, font=("Segoe UI", 9)
        )
        self.cmb_icici_mode.pack(side="left", padx=(6, 16))
        tk.Checkbutton(src_row, text="Filter Active Prev-Month Funds", variable=self.var_md_filter_prev, bg=self.CARD_BG, font=("Segoe UI", 9)).pack(side="left", padx=(0, 12))
        tk.Checkbutton(src_row, text="Skip Star Union Dai-ichi", variable=self.var_md_skip_star, bg=self.CARD_BG, font=("Segoe UI", 9)).pack(side="left")

        self._add_file_row(opt, 2, "ICICI Results JSON:", self.var_md_icici_json, lambda: self._browse_json(self.var_md_icici_json))
        self._add_file_row(opt, 3, "ICICI Discovered Map:", self.var_md_icici_disc, lambda: self._browse_json(self.var_md_icici_disc))

        # Action Bar
        bar = tk.Frame(container, bg=self.BG)
        bar.pack(fill="x", pady=(0, 8))
        self.btn_md_run = ttk.Button(bar, text="▶  Run MD Capture", style="Primary.TButton", command=self._on_run_md)
        self.btn_md_run.pack(side="left", padx=(0, 8))
        self.btn_md_audit = ttk.Button(bar, text="✓  Audit MD Output", style="Secondary.TButton", command=self._on_audit_md)
        self.btn_md_audit.pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="📂  Open MD Output", style="Secondary.TButton", command=lambda: _open_path(self.var_md_output.get())).pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="📖  MD README", style="Secondary.TButton", command=self._on_open_md_guide).pack(side="left")
        self.progress2 = ttk.Progressbar(bar, mode="indeterminate", length=160)
        self.progress2.pack(side="right")

        # KPI Cards
        kpi = tk.Frame(container, bg=self.BG)
        kpi.pack(fill="x", pady=(0, 8))
        for i in range(4):
            kpi.columnconfigure(i, weight=1)
        self._add_kpi_card(kpi, 0, "ACTIVE FUNDS", self.md_kpi_total, self.md_kpi_total_sub)
        self._add_kpi_card(kpi, 1, "POPULATED", self.md_kpi_pop, self.md_kpi_pop_sub)
        self._add_kpi_card(kpi, 2, "BLANK / SKIPPED", self.md_kpi_blank, self.md_kpi_blank_sub)
        self._add_kpi_card(kpi, 3, "ICICI MATCHED", self.md_kpi_icici, self.md_kpi_icici_sub)

        self.txt_log2 = self._add_log_console(container, "Modified Duration Extraction & Audit Log")

    # =========================================================================
    # SHARED WIDGET HELPERS
    # =========================================================================
    def _add_file_row(self, parent, row, label_text, var, browse_cmd):
        tk.Label(parent, text=label_text, bg=self.CARD_BG, fg=self.TEXT, font=("Segoe UI", 9), width=20, anchor="w").grid(
            row=row, column=0, sticky="w", pady=2
        )
        ttk.Entry(parent, textvariable=var, font=("Segoe UI", 9)).grid(row=row, column=1, columnspan=2, sticky="ew", padx=(6, 8), pady=2)
        ttk.Button(parent, text="Browse...", command=browse_cmd, width=10).grid(row=row, column=3, pady=2)

    def _add_master_row(self, parent, row, label_text, var, key):
        tk.Label(parent, text=label_text, bg=self.CARD_BG, fg=self.TEXT, font=("Segoe UI", 9), width=20, anchor="w").grid(
            row=row, column=0, sticky="w", pady=2
        )
        ttk.Entry(parent, textvariable=var, font=("Segoe UI", 9)).grid(row=row, column=1, sticky="ew", padx=(6, 8), pady=2)
        status_lbl = tk.Label(parent, text="Checking", width=10, font=("Segoe UI", 8, "bold"), padx=6, pady=2)
        status_lbl.grid(row=row, column=2, padx=(0, 8), pady=2)
        self.status_labels[key] = (status_lbl, var)
        if key == "mapper":
            btn_box = tk.Frame(parent, bg=self.CARD_BG)
            btn_box.grid(row=row, column=3, sticky="ew", pady=2)
            ttk.Button(btn_box, text="Browse...", command=lambda v=var: self._browse_master(v), width=9).pack(side="left", padx=(0, 4))
            ttk.Button(btn_box, text="+ New...", command=self._on_create_mapper, width=8).pack(side="left")
        else:
            ttk.Button(parent, text="Browse...", command=lambda v=var: self._browse_master(v), width=18).grid(row=row, column=3, pady=2)

    def _add_kpi_card(self, parent, col, title, val_var, sub_var):
        padx = (0, 8) if col < 3 else (0, 0)
        card = tk.Frame(parent, bg=self.CARD_BG, highlightbackground=self.BORDER, highlightthickness=1)
        card.grid(row=0, column=col, sticky="nsew", padx=padx)
        tk.Label(card, text=title, bg=self.CARD_BG, fg=self.MUTED, font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=12, pady=(8, 2))
        tk.Label(card, textvariable=val_var, bg=self.CARD_BG, fg=self.NAVY, font=("Segoe UI", 14, "bold")).pack(anchor="w", padx=12)
        tk.Label(card, textvariable=sub_var, bg=self.CARD_BG, fg=self.MUTED, font=("Segoe UI", 8)).pack(anchor="w", padx=12, pady=(0, 8))

    def _add_log_console(self, parent, title):
        log_card = tk.Frame(parent, bg=self.CARD_BG, highlightbackground=self.BORDER, highlightthickness=1)
        log_card.pack(fill="both", expand=True)
        hdr = tk.Frame(log_card, bg=self.CARD_BG)
        hdr.pack(fill="x", padx=12, pady=(6, 4))
        tk.Label(hdr, text=title, bg=self.CARD_BG, fg=self.NAVY, font=("Segoe UI", 9, "bold")).pack(side="left")
        txt = ScrolledText(
            log_card, font=("Consolas", 9), bg="#0F172A", fg="#E2E8F0",
            insertbackground="#FFFFFF", relief="flat", wrap="word", padx=10, pady=8, height=10
        )
        ttk.Button(hdr, text="Clear Log", command=lambda t=txt: self._clear_log(t)).pack(side="right")
        txt.pack(fill="both", expand=True, padx=12, pady=(0, 10))
        txt.configure(state="disabled")
        return txt

    # =========================================================================
    # FILE BROWSERS & DROPDOWN INSPECTORS
    # =========================================================================
    def _browse_input(self):
        p = filedialog.askopenfilename(title="Select Input Portfolio Excel", filetypes=[("Excel files", "*.xlsx")])
        if p:
            self.var_input.set(p)
            base, ext = os.path.splitext(p)
            self.var_output.set(f"{base}_AUTOMATED{ext}")
            self._inspect_portfolio_sheets()

    def _browse_output(self):
        p = filedialog.asksaveasfilename(title="Save Portfolio Output As", defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if p:
            self.var_output.set(p)

    def _browse_master(self, var: tk.StringVar):
        p = filedialog.askopenfilename(title="Select Master Excel File", filetypes=[("Excel files", "*.xlsx")])
        if p:
            var.set(p)
            self._refresh_master_statuses()

    def _on_create_mapper(self):
        cur = self.var_mapper.get().strip()
        init_dir = os.path.dirname(cur) if cur and os.path.dirname(cur) else BASE_DIR
        init_name = os.path.basename(cur) if cur else "company_mapping_master.xlsx"
        p = filedialog.asksaveasfilename(
            title="Create New Company Mapper (.xlsx)",
            initialdir=init_dir,
            initialfile=init_name,
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
        )
        if not p:
            return
        try:
            create_empty_mapper(p)
            self.var_mapper.set(p)
            self._refresh_master_statuses()
            messagebox.showinfo(
                "Company Mapper Created",
                f"Created new blank mapper template:\n{p}\n\n"
                "Unknown holdings from your first run will now be logged here automatically.",
            )
        except Exception as exc:
            messagebox.showerror("Mapper Create Error", f"Could not create mapper:\n{exc}")

    def _browse_md_input(self):
        p = filedialog.askopenfilename(title="Select Base MD Benchmark Excel", filetypes=[("Excel files", "*.xlsx")])
        if p:
            self.var_md_input.set(p)
            self._inspect_md_columns()
            self._sync_md_output_name()

    def _browse_md_factsheet_dir(self):
        d = filedialog.askdirectory(title="Select Factsheet Folder")
        if d:
            self.var_md_factsheet.set(d)

    def _browse_md_output(self):
        p = filedialog.asksaveasfilename(title="Save MD Output As", defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if p:
            self.var_md_output.set(p)

    def _browse_json(self, var: tk.StringVar):
        p = filedialog.askopenfilename(title="Select ICICI JSON File", filetypes=[("JSON files", "*.json")])
        if p:
            var.set(p)

    def _sync_md_output_name(self):
        in_p = self.var_md_input.get().strip()
        target_m = self.var_md_target.get().strip() or "November"
        folder = os.path.dirname(in_p) if in_p else BASE_DIR
        self.var_md_output.set(os.path.join(folder, f"Fund List_MD_{target_m}.xlsx"))

    def _inspect_portfolio_sheets(self):
        p = self.var_input.get().strip()
        if not p or not os.path.exists(p):
            self.cmb_sheet["values"] = ["Sheet1"]
            return
        try:
            wb = openpyxl.load_workbook(p, read_only=True)
            names = list(wb.sheetnames)
            wb.close()
            self.cmb_sheet["values"] = names
            self.var_sheet.set("Sheet1" if "Sheet1" in names else names[0])
        except Exception:
            self.cmb_sheet["values"] = ["Sheet1"]

    def _inspect_md_columns(self):
        p = self.var_md_input.get().strip()
        opts = ["Auto-Detect Latest"]
        if p and os.path.exists(p):
            try:
                wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
                ws = wb["Sheet2"] if "Sheet2" in wb.sheetnames else wb.active
                hdrs = [str(c or "").strip() for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
                wb.close()
                md_cols = [h for h in hdrs if re.search(r"modified\s+duration\s+[a-z]+", h, re.I)]
                opts.extend(md_cols)
                if md_cols:
                    # Suggest next target month automatically
                    last_h = md_cols[-1].lower()
                    for idx, m_name in enumerate(MONTHS_LIST):
                        if m_name[:3].lower() in last_h:
                            self.var_md_target.set(MONTHS_LIST[(idx + 1) % 12])
                            break
            except Exception:
                pass
        self.cmb_md_prev["values"] = opts
        self.var_md_prev.set("Auto-Detect Latest")

    def _refresh_master_statuses(self):
        for key, (lbl, var) in self.status_labels.items():
            path = var.get().strip()
            if path and os.path.exists(path):
                lbl.configure(text="FOUND", bg=self.OK_BG, fg=self.OK_FG)
            elif key == "mapper":
                lbl.configure(text="AUTO-NEW", bg=self.WARN_BG, fg=self.WARN_FG)
            else:
                lbl.configure(text="MISSING", bg=self.ERR_BG, fg=self.ERR_FG)

        mapper_path = self.var_mapper.get().strip()
        if mapper_path and os.path.exists(mapper_path):
            try:
                wb = openpyxl.load_workbook(mapper_path, read_only=True, data_only=True)
                ws = wb.active
                pending_cnt = sum(
                    1 for r in list(ws.iter_rows(values_only=True))[1:]
                    if r and len(r) > 5 and str(r[5] or "").strip().lower() == "pending"
                )
                wb.close()
                if pending_cnt > 0:
                    self.var_pending_badge.set(f"Mapper: {pending_cnt} Pending Review")
                    self.lbl_pending.configure(bg=self.WARN_BG, fg=self.WARN_FG)
                else:
                    self.var_pending_badge.set("Mapper: 0 Pending (All Clear)")
                    self.lbl_pending.configure(bg=self.OK_BG, fg=self.OK_FG)
            except Exception:
                self.var_pending_badge.set("Mapper: Ready")
        else:
            self.var_pending_badge.set("First Run: Mapper Auto-Creates")
            self.lbl_pending.configure(bg=self.WARN_BG, fg=self.WARN_FG)

    # =========================================================================
    # LOGGING & EXECUTION CONTROL
    # =========================================================================
    def _append_log(self, txt_widget: ScrolledText, text: str):
        txt_widget.configure(state="normal")
        txt_widget.insert("end", text)
        txt_widget.see("end")
        txt_widget.configure(state="disabled")

    def _clear_log(self, txt_widget: ScrolledText):
        txt_widget.configure(state="normal")
        txt_widget.delete("1.0", "end")
        txt_widget.configure(state="disabled")

    def _set_busy(self, busy: bool):
        self.is_running = busy
        state = "disabled" if busy else "normal"
        for btn in (self.btn_run, self.btn_verify, self.btn_md_run, self.btn_md_audit):
            btn.configure(state=state)
        for pb in (self.progress1, self.progress2):
            if busy:
                pb.start(12)
            else:
                pb.stop()

    # --- TAB 1 ACTIONS ---
    def _on_run_portfolio(self):
        if self.is_running:
            return
        in_path = self.var_input.get().strip()
        out_path = self.var_output.get().strip()
        if not in_path or not os.path.exists(in_path):
            messagebox.showerror("Missing Input", "Please select a valid Input Portfolio (.xlsx) file.")
            return
        if not out_path:
            base, ext = os.path.splitext(in_path)
            out_path = f"{base}_AUTOMATED{ext}"
            self.var_output.set(out_path)

        missing_masters = [
            name for name, v in [
                ("Instrument Master", self.var_im.get().strip()),
                ("Company Master", self.var_cm.get().strip()),
                ("Nature Mapping", self.var_nm.get().strip()),
            ] if not v or not os.path.exists(v)
        ]
        if missing_masters:
            messagebox.showerror("Missing Masters", "Missing required master files:\n- " + "\n- ".join(missing_masters))
            return

        self._clear_log(self.txt_log1)
        self._set_busy(True)
        thresh = STRICTNESS_OPTIONS.get(self.var_strictness.get(), 0.88)

        def worker():
            old_out, old_err = sys.stdout, sys.stderr
            writer = _QueueWriter(self.log_queue, "tab1")
            sys.stdout = writer
            sys.stderr = writer
            try:
                summary = run_pipeline(
                    input_path=in_path,
                    output_path=out_path,
                    mapper_path=self.var_mapper.get().strip(),
                    im_path=self.var_im.get().strip(),
                    cm_path=self.var_cm.get().strip(),
                    nm_path=self.var_nm.get().strip(),
                    sheet_name=self.var_sheet.get().strip() or None,
                    fuzzy_threshold=thresh,
                    apply_corpus_gate=self.var_opt_gate.get(),
                    apply_rules=self.var_opt_rules.get(),
                    log_pending=self.var_opt_pending.get(),
                )
                self.log_queue.put(("done_tab1", summary))
            except Exception as exc:
                import traceback
                self.log_queue.put(("error", ("tab1", f"{exc}\n{traceback.format_exc()}")))
            finally:
                sys.stdout = old_out
                sys.stderr = old_err

        threading.Thread(target=worker, daemon=True).start()

    def _on_verify_portfolio(self):
        out_path = self.var_output.get().strip()
        nm_path = self.var_nm.get().strip()
        if not out_path or not os.path.exists(out_path):
            messagebox.showwarning("Output Not Found", "Please select or generate an output file first.")
            return
        self._set_busy(True)

        def worker():
            try:
                wb_nm = openpyxl.load_workbook(nm_path, read_only=True, data_only=True)
                nm = {str(r[0]).strip().lower(): str(r[1]).strip() for r in list(wb_nm.active.iter_rows(values_only=True))[1:] if r[0]}
                wb_nm.close()

                wb = openpyxl.load_workbook(out_path, data_only=True)
                ws1 = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.active
                ws2 = wb["Sheet2"]
                hdr1 = {str(ws1.cell(1, c).value or "").strip(): c for c in range(1, ws1.max_column + 1)}

                flagged_funds = set()
                pass_funds = set()
                issues = []
                for r in range(2, ws2.max_row + 1):
                    fname = str(ws2.cell(r, 1).value or "").strip()
                    sum_pct = float(ws2.cell(r, 3).value or 0.0)
                    sum_inv = ws2.cell(r, 4).value
                    if 99.0 <= sum_pct <= 101.0:
                        pass_funds.add(fname)
                    else:
                        flagged_funds.add(fname)
                        if sum_inv not in (None, ""):
                            issues.append(f"Flagged fund '{fname}' has SUM_OF_INVESTMENT_VALUE={sum_inv}")

                nat_mismatches = sov_missing = eq_violations = flag_inv_leaks = sov_total = 0
                c_fund = hdr1["PDF_FUND_NAME"]
                c_pdf = hdr1["PDF_COMPANY_NAME"]
                c_db = hdr1["PDF_COMPANY_NAME_AS_PER_DATABASE"]
                c_inst = hdr1["INSTRUMENT_NAME_AS_PER_DATABASE"]
                c_nat = hdr1["NATURE_AS_PER_DATABASE"]
                c_inv = hdr1["INVESTMENT_VALUE"]
                c_rat = hdr1["RATING"]
                c_cpn = hdr1["COUPON"]

                for r in range(2, ws1.max_row + 1):
                    fname = str(ws1.cell(r, c_fund).value or "").strip()
                    pdf_co = str(ws1.cell(r, c_pdf).value or "")
                    db_co = str(ws1.cell(r, c_db).value or "")
                    inst = str(ws1.cell(r, c_inst).value or "")
                    nat = str(ws1.cell(r, c_nat).value or "")
                    inv = ws1.cell(r, c_inv).value
                    rat = str(ws1.cell(r, c_rat).value or "")
                    cpn = ws1.cell(r, c_cpn).value

                    if fname in flagged_funds and inv not in (None, ""):
                        flag_inv_leaks += 1
                    if inst and inst.lower() in nm and nat != nm[inst.lower()]:
                        nat_mismatches += 1
                    if inst in ("SDL", "Gilt", "T Bill"):
                        sov_total += 1
                        if rat != "Sovereign":
                            sov_missing += 1
                    if inst == "Equity":
                        if cpn not in (None, "") or re.search(r"\b(?:MUTUAL\s+)?FUNDS?\b|\bETFS?\b", pdf_co, re.I) or re.search(r"\b(?:MUTUAL\s+)?FUNDS?\b|\bETFS?\b", db_co, re.I):
                            eq_violations += 1
                wb.close()

                all_ok = (nat_mismatches == 0 and sov_missing == 0 and eq_violations == 0 and flag_inv_leaks == 0 and not issues)
                report = "\n".join([
                    "\n" + "=" * 70,
                    " PORTFOLIO OUTPUT VERIFICATION REPORT",
                    "=" * 70,
                    f" File Audited        : {out_path}",
                    f" Sheet2 Funds        : {len(pass_funds)} PASS | {len(flagged_funds)} FLAGGED",
                    f" Sovereign Rows      : {sov_total} (Missing Rating: {sov_missing})",
                    f" Nature Mismatches   : {nat_mismatches}",
                    f" Equity Violations   : {eq_violations}",
                    f" Flagged Inv Leaks   : {flag_inv_leaks}",
                    " RESULT              : " + ("ALL CHECKS PASSED" if all_ok else "ISSUES DETECTED"),
                    "=" * 70 + "\n",
                ])
                self.log_queue.put(("verify_done", ("tab1", report, all_ok)))
            except Exception as exc:
                self.log_queue.put(("error", ("tab1", f"Verification failed: {exc}")))

        threading.Thread(target=worker, daemon=True).start()

    # --- TAB 2 ACTIONS ---
    def _on_run_md(self):
        if self.is_running:
            return
        in_p = self.var_md_input.get().strip()
        out_p = self.var_md_output.get().strip()
        fs_dir = self.var_md_factsheet.get().strip()
        if not in_p or not os.path.exists(in_p):
            messagebox.showerror("Missing Input", "Please select a valid Base MD Benchmark Excel file.")
            return
        if not fs_dir or not os.path.exists(fs_dir):
            messagebox.showerror("Missing Folder", "Please select the Factsheet folder.")
            return

        prev_sel = self.var_md_prev.get().strip()
        if prev_sel.startswith("Modified Duration "):
            prev_arg = prev_sel.replace("Modified Duration ", "").strip()
        else:
            prev_arg = None

        target_m = self.var_md_target.get().strip() or "November"
        icici_mode = ICICI_SOURCE_MODES.get(self.var_md_icici_mode.get(), "cached")

        self._clear_log(self.txt_log2)
        self._set_busy(True)

        def worker():
            old_out, old_err = sys.stdout, sys.stderr
            writer = _QueueWriter(self.log_queue, "tab2")
            sys.stdout = writer
            sys.stderr = writer
            try:
                summary = run_md_pipeline(
                    input_file=in_p,
                    output_file=out_p,
                    target_month=target_m,
                    prev_month=prev_arg,
                    factsheet_dir=fs_dir,
                    icici_mode=icici_mode,
                    icici_json_path=self.var_md_icici_json.get().strip() or None,
                    icici_discovered_path=self.var_md_icici_disc.get().strip() or None,
                    skip_star_union=self.var_md_skip_star.get(),
                    filter_prev_month=self.var_md_filter_prev.get(),
                )
                self.log_queue.put(("done_tab2", summary))
            except Exception as exc:
                import traceback
                self.log_queue.put(("error", ("tab2", f"{exc}\n{traceback.format_exc()}")))
            finally:
                sys.stdout = old_out
                sys.stderr = old_err

        threading.Thread(target=worker, daemon=True).start()

    def _on_audit_md(self):
        out_p = self.var_md_output.get().strip()
        if not out_p or not os.path.exists(out_p):
            messagebox.showwarning("Output Not Found", "Please select or generate an MD Output workbook first.")
            return
        self._set_busy(True)

        def worker():
            try:
                wb = openpyxl.load_workbook(out_p, data_only=True)
                ws = wb.active
                hdrs = [str(ws.cell(1, c).value or "").strip() for c in range(1, ws.max_column + 1)]
                target_col = None
                for idx in range(len(hdrs), 0, -1):
                    if re.search(r"modified\s+duration\s+[a-z]+", hdrs[idx - 1], re.I):
                        target_col = idx
                        break
                total = populated = star_skip = birla_blank = other_blank = bad_range = 0
                blanks_list = []
                for r in range(2, ws.max_row + 1):
                    ins = str(ws.cell(r, 1).value or "").strip()
                    fn = str(ws.cell(r, 2).value or "").strip()
                    if not ins:
                        continue
                    total += 1
                    val = ws.cell(r, target_col).value if target_col else None
                    if val is not None and str(val).strip() != "":
                        populated += 1
                        try:
                            fv = float(val)
                            if not (0.0 <= fv <= 25.0):
                                bad_range += 1
                                blanks_list.append(f"Row {r} ({ins} | {fn}): out of range value {val}")
                        except Exception:
                            bad_range += 1
                            blanks_list.append(f"Row {r} ({ins} | {fn}): non-numeric {val}")
                    else:
                        if "Star Union" in ins:
                            star_skip += 1
                        elif "Birla" in ins:
                            birla_blank += 1
                        else:
                            other_blank += 1
                            blanks_list.append(f"Row {r} ({ins} | {fn}): Blank")
                wb.close()

                ok = (bad_range == 0 and other_blank == 0)
                lines = [
                    "\n" + "=" * 70,
                    " MODIFIED DURATION OUTPUT AUDIT REPORT",
                    "=" * 70,
                    f" File Audited      : {out_p}",
                    f" Target Column     : {hdrs[target_col - 1] if target_col else 'Unknown'}",
                    f" Total Funds       : {total}",
                    f" Populated Funds   : {populated}",
                    f" Star Union Skip   : {star_skip}",
                    f" Birla Group Blank : {birla_blank}",
                    f" Unexpected Blanks : {other_blank}",
                    f" Out-of-Range/Err  : {bad_range}",
                    " RESULT            : " + ("ALL CHECKS PASSED" if ok else "REVIEW BLANK/RANGE ITEMS BELOW"),
                ]
                lines.extend(["  * " + x for x in blanks_list[:20]])
                lines.append("=" * 70 + "\n")
                self.log_queue.put(("verify_done", ("tab2", "\n".join(lines), ok)))
            except Exception as exc:
                self.log_queue.put(("error", ("tab2", f"MD Audit failed: {exc}")))

        threading.Thread(target=worker, daemon=True).start()

    def _on_open_mapper(self):
        p = self.var_mapper.get().strip() or os.path.join(BASE_DIR, "company_mapping_master.xlsx")
        if not os.path.exists(p):
            if messagebox.askyesno(
                "Create New Mapper?",
                f"Company Mapper file does not exist yet at:\n{p}\n\nCreate a new blank mapper template now?",
            ):
                try:
                    create_empty_mapper(p)
                    self.var_mapper.set(p)
                    self._refresh_master_statuses()
                except Exception as exc:
                    messagebox.showerror("Mapper Create Error", f"Could not create mapper:\n{exc}")
                    return
            else:
                return
        _open_path(p)
        self.root.after(1500, self._refresh_master_statuses)

    def _on_open_guide(self):
        for fname in ["OPERATIONS_GUIDE.md", "RULES_AND_METHODOLOGY.md", "README.md"]:
            p = _find_file(fname, fname)
            if p and os.path.exists(p):
                _open_path(p)
                return
        messagebox.showinfo("Guide", "Operations guide not found.")

    def _on_open_md_guide(self):
        for cand in [
            os.path.join(BASE_DIR, "README.md"),
            os.path.join(PROJECT_ROOT, "Mdcapture", "README.md"),
            os.path.join(PROJECT_ROOT, "README.md"),
        ]:
            if os.path.exists(cand):
                _open_path(cand)
                return
        messagebox.showinfo("MD Guide", "Mdcapture README.md not found.")

    def _poll_queue(self):
        try:
            while True:
                kind, payload = self.log_queue.get_nowait()
                if kind == "log":
                    tab, msg = payload
                    self._append_log(self.txt_log1 if tab == "tab1" else self.txt_log2, msg)
                elif kind == "done_tab1":
                    self._set_busy(False)
                    self._refresh_master_statuses()
                    tot = payload["total_rows"] or 1
                    matched = payload["approved"] + payload["review"]
                    self.kpi_rows.set(f"{payload['total_rows']:,}")
                    self.kpi_rows_sub.set(f"Pending: {payload['pending']}")
                    self.kpi_match.set(f"{matched / tot * 100:.2f}%")
                    self.kpi_match_sub.set(f"Appr: {payload['approved']:,} | Rev: {payload['review']}")
                    self.kpi_qc.set(f"{payload['pass_funds']} / {payload['total_funds']}")
                    self.kpi_qc_sub.set(f"Flagged (blank/highlighted): {payload['flagged_funds']}")
                    self.kpi_sov.set(f"{payload['sovereign_rows']:,}")
                    self.kpi_sov_sub.set("SDL, Gilt & T Bill -> Sovereign")
                    messagebox.showinfo(
                        "Portfolio Processing Complete",
                        f"Saved:\n{payload['output_path']}\n\n"
                        f"Matched: {matched}/{payload['total_rows']} | Pending: {payload['pending']}\n"
                        f"Funds PASS: {payload['pass_funds']} | Flagged: {payload['flagged_funds']}",
                    )
                elif kind == "done_tab2":
                    self._set_busy(False)
                    self.md_kpi_total.set(f"{payload['total_funds']}")
                    self.md_kpi_total_sub.set(f"From {payload['prev_col_header']}")
                    self.md_kpi_pop.set(f"{payload['populated']}")
                    self.md_kpi_pop_sub.set(f"Col: {payload['target_col_header']}")
                    self.md_kpi_blank.set(f"{payload['blank']}")
                    self.md_kpi_blank_sub.set("Skipped / Unreleased")
                    self.md_kpi_icici.set(f"{payload['icici_matched']}")
                    self.md_kpi_icici_sub.set("ICICI Prudential funds")
                    messagebox.showinfo(
                        "MD Capture Complete",
                        f"Saved:\n{payload['output_file']}\n\n"
                        f"Active Funds: {payload['total_funds']}\n"
                        f"Populated: {payload['populated']} | Blank/Skipped: {payload['blank']}",
                    )
                elif kind == "verify_done":
                    self._set_busy(False)
                    tab, msg, ok = payload
                    self._append_log(self.txt_log1 if tab == "tab1" else self.txt_log2, msg)
                    if ok:
                        messagebox.showinfo("Audit Passed", "All verification checks passed!")
                    else:
                        messagebox.showwarning("Audit Review Needed", "Some items need attention. See the log console.")
                elif kind == "error":
                    self._set_busy(False)
                    tab, msg = payload
                    self._append_log(self.txt_log1 if tab == "tab1" else self.txt_log2, f"\n[ERROR] {msg}\n")
                    messagebox.showerror("Error", str(msg).splitlines()[0])
        except queue.Empty:
            pass
        self.root.after(100, self._poll_queue)


def main():
    _enable_high_dpi()
    root = tk.Tk()
    InsuranceProcessorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
