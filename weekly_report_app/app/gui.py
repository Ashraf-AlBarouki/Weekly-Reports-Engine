from __future__ import annotations

import os
import threading
from pathlib import Path
import pandas as pd
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from weekly_report_app.core.manifest import (
    add_file_to_week, add_file_to_week_checked, create_week, create_year_week_folders, sync_week_folder_files, ensure_config_files, list_weeks, load_manifest,
    update_manifest_file, remove_manifest_file, add_duplicate_as_renamed_file, replace_existing_with_duplicate,
)
from weekly_report_app.core.models import RETAILERS, REPORT_TYPES
from weekly_report_app.core.processor import process_week, process_all_weeks, build_master_all_weeks
from weekly_report_app.core.analytics import search_items, stockout_analysis, retailer_performance, export_history_insights
from weekly_report_app.core.warnings import warnings_all_weeks
from weekly_report_app.core.validation import validate_week_manifest
from weekly_report_app.core.tagging import guess_file_tag
from weekly_report_app.core.parsers import PARSER_REGISTRY
from weekly_report_app.core.paths import source_files_dir, weekly_output_path
from weekly_report_app.core.cache import clear_cache
from weekly_report_app.core.duplicates import load_duplicates, remove_duplicate, scan_and_park_existing_duplicates
from weekly_report_app.core.store_key import ensure_outlet_key, outlet_key_path, load_outlet_key
from weekly_report_app.core.item_category import ensure_item_category, item_category_path
from weekly_report_app.core.code_map_manager import (
    REQUIRED_CODE_MAP_COLUMNS, DEFAULT_MATCH_TYPES,
    add_mapping, update_mapping, delete_mapping, search_code_map,
    replace_code_map_from_file, code_map_summary, ensure_code_map,
)

APP_TITLE = "AMT Weekly Retailer Report Processor"


class TagDialog(tk.Toplevel):
    def __init__(self, parent, title: str, retailer: str = "", report_type: str = "", enabled: bool = True):
        super().__init__(parent)
        self.title(title)
        self.resizable(False, False)
        self.result = None
        self.retailer_var = tk.StringVar(value=retailer or RETAILERS[0])
        self.type_var = tk.StringVar(value=report_type or REPORT_TYPES[0])
        self.enabled_var = tk.BooleanVar(value=enabled)
        ttk.Label(self, text="Retailer").grid(row=0, column=0, padx=10, pady=8, sticky="w")
        ttk.Combobox(self, textvariable=self.retailer_var, values=RETAILERS, state="readonly", width=24).grid(row=0, column=1, padx=10, pady=8)
        ttk.Label(self, text="Report Type").grid(row=1, column=0, padx=10, pady=8, sticky="w")
        ttk.Combobox(self, textvariable=self.type_var, values=REPORT_TYPES, state="readonly", width=24).grid(row=1, column=1, padx=10, pady=8)
        ttk.Checkbutton(self, text="Enabled", variable=self.enabled_var).grid(row=2, column=1, padx=10, pady=8, sticky="w")
        btns = ttk.Frame(self)
        btns.grid(row=3, column=0, columnspan=2, padx=10, pady=12, sticky="e")
        ttk.Button(btns, text="Cancel", command=self.destroy).pack(side="right", padx=4)
        ttk.Button(btns, text="OK", command=self._ok).pack(side="right", padx=4)
        self.grab_set()
        self.transient(parent)
        self.wait_visibility()
        self.focus()

    def _ok(self):
        self.result = (self.retailer_var.get(), self.type_var.get(), self.enabled_var.get())
        self.destroy()


class CodeMapDialog(tk.Toplevel):
    def __init__(self, parent, title: str, initial: dict | None = None):
        super().__init__(parent)
        self.title(title)
        self.resizable(False, False)
        self.result = None
        initial = initial or {}
        self.vars: dict[str, tk.StringVar] = {}
        for r, col in enumerate(REQUIRED_CODE_MAP_COLUMNS):
            ttk.Label(self, text=col).grid(row=r, column=0, padx=10, pady=5, sticky="w")
            value = str(initial.get(col, "") or "")
            var = tk.StringVar(value=value)
            self.vars[col] = var
            if col == "Retailer":
                w = ttk.Combobox(self, textvariable=var, values=RETAILERS + ["ANY"], width=42)
            elif col == "Match_Type":
                w = ttk.Combobox(self, textvariable=var, values=DEFAULT_MATCH_TYPES, width=42)
            else:
                w = ttk.Entry(self, textvariable=var, width=45)
            w.grid(row=r, column=1, padx=10, pady=5, sticky="ew")
        btns = ttk.Frame(self)
        btns.grid(row=len(REQUIRED_CODE_MAP_COLUMNS), column=0, columnspan=2, padx=10, pady=12, sticky="e")
        ttk.Button(btns, text="Cancel", command=self.destroy).pack(side="right", padx=4)
        ttk.Button(btns, text="Save", command=self._ok).pack(side="right", padx=4)
        self.grab_set()
        self.transient(parent)
        self.wait_visibility()
        self.focus()

    def _ok(self):
        row = {c: self.vars[c].get().strip() for c in REQUIRED_CODE_MAP_COLUMNS}
        if not row["Retailer"] or not row["Retailer_Code"] or not row["AMT_Code"]:
            messagebox.showwarning("Missing data", "Retailer, Retailer_Code, and AMT_Code are required.")
            return
        self.result = row
        self.destroy()


class StoreMapDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("Add Store / City Mapping")
        self.resizable(False, False)
        self.result = None
        fields = ["Account", "AC Outlet naming", "Outlet name", "City", "Tier"]
        self.vars = {f: tk.StringVar(value="") for f in fields}
        for r, f in enumerate(fields):
            ttk.Label(self, text=f).grid(row=r, column=0, padx=10, pady=5, sticky="w")
            if f == "Account":
                w = ttk.Combobox(self, textvariable=self.vars[f], values=RETAILERS, width=38)
            elif f == "City":
                w = ttk.Combobox(self, textvariable=self.vars[f], values=["Dubai", "Abu Dhabi", "Sharjah", "Al Ain", "Ajman", "RAK", "Fujairah", "Online"], width=38)
            else:
                w = ttk.Entry(self, textvariable=self.vars[f], width=40)
            w.grid(row=r, column=1, padx=10, pady=5, sticky="ew")
        btns = ttk.Frame(self)
        btns.grid(row=len(fields), column=0, columnspan=2, padx=10, pady=12, sticky="e")
        ttk.Button(btns, text="Cancel", command=self.destroy).pack(side="right", padx=4)
        ttk.Button(btns, text="Save", command=self._ok).pack(side="right", padx=4)
        self.grab_set()
        self.transient(parent)
        self.wait_visibility()
        self.focus()

    def _ok(self):
        row = {k: v.get().strip() for k, v in self.vars.items()}
        if not row["Account"] or not (row["AC Outlet naming"] or row["Outlet name"]) or not row["City"]:
            messagebox.showwarning("Missing data", "Account, City, and at least Store Code or Store Name are required.")
            return
        self.result = row
        self.destroy()


class WeeklyReportApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1280x820")
        self.master_folder = tk.StringVar(value=os.getcwd())
        self.selected_week = tk.StringVar(value="")
        self.year_var = tk.IntVar(value=2026)
        self.week_num_var = tk.IntVar(value=18)
        self.cm_search = tk.StringVar(value="")
        self.cm_retailer = tk.StringVar(value="")
        self._configure_style()
        self._build_ui()
        self._refresh_all_views()

    def _configure_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TFrame", background="#F7F9FC")
        style.configure("TLabelframe", background="#F7F9FC")
        style.configure("TLabelframe.Label", font=("Segoe UI", 10, "bold"), foreground="#1F4E79")
        style.configure("TLabel", background="#F7F9FC", font=("Segoe UI", 9))
        style.configure("TButton", font=("Segoe UI", 9), padding=6)
        style.configure("Accent.TButton", font=("Segoe UI", 9, "bold"), padding=7)
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))
        style.configure("Treeview", rowheight=24)

    @property
    def root_path(self) -> Path:
        return Path(self.master_folder.get()).resolve()


    def _make_scrollable_tab(self) -> tuple[ttk.Frame, ttk.Frame]:
        outer = ttk.Frame(self.nb)
        canvas = tk.Canvas(outer, borderwidth=0, highlightthickness=0, background="#F7F9FC")
        vbar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vbar.set)
        vbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        inner = ttk.Frame(canvas, padding=8)
        window_id = canvas.create_window((0, 0), window=inner, anchor="nw")
        inner.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(window_id, width=e.width))
        def _wheel(event):
            try:
                canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            except Exception:
                pass
        canvas.bind("<Enter>", lambda _e: canvas.bind_all("<MouseWheel>", _wheel))
        canvas.bind("<Leave>", lambda _e: canvas.unbind_all("<MouseWheel>"))
        return outer, inner
    def _build_ui(self):
        header = ttk.Frame(self, padding=(12, 10))
        header.pack(fill="x")
        ttk.Label(header, text="AMT DJI Weekly Retail Intelligence", font=("Segoe UI", 18, "bold"), foreground="#1F4E79").pack(side="left")
        ttk.Label(header, text="  •  Week folders → validated reports → Master RAW → management dashboard", font=("Segoe UI", 10), foreground="#4B5563").pack(side="left", padx=8)
        top = ttk.Frame(self, padding=8)
        top.pack(fill="x")
        ttk.Label(top, text="Master Folder").pack(side="left")
        ttk.Entry(top, textvariable=self.master_folder, width=90).pack(side="left", padx=6, fill="x", expand=True)
        ttk.Button(top, text="Browse", command=self._browse_master).pack(side="left", padx=3)
        ttk.Button(top, text="Initialize", command=self._init_folder).pack(side="left", padx=3)
        ttk.Button(top, text="Process Week", command=self._process_selected_week).pack(side="left", padx=3)
        ttk.Button(top, text="Build Master-Master RAW", command=self._build_master).pack(side="left", padx=3)

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=8, pady=8)
        self.week_tab_outer, self.week_tab = self._make_scrollable_tab()
        self.files_tab = ttk.Frame(self.nb, padding=8)
        self.duplicates_tab = ttk.Frame(self.nb, padding=8)
        self.code_map_tab = ttk.Frame(self.nb, padding=8)
        self.warn_tab = ttk.Frame(self.nb, padding=8)
        self.store_tab_outer, self.store_tab = self._make_scrollable_tab()
        self.history_tab_outer, self.history_tab = self._make_scrollable_tab()
        self.settings_tab_outer, self.settings_tab = self._make_scrollable_tab()
        self.log_tab = ttk.Frame(self.nb, padding=8)
        self.nb.add(self.week_tab_outer, text="1. Year & Week Folders")
        self.nb.add(self.files_tab, text="2. Reports & Tags")
        self.nb.add(self.duplicates_tab, text="3. Duplicate Review")
        self.nb.add(self.warn_tab, text="4. Warnings & Missing Reports")
        self.nb.add(self.code_map_tab, text="Code Map")
        self.nb.add(self.store_tab_outer, text="Store & City Key")
        self.nb.add(self.history_tab_outer, text="History & Forecast Signals")
        self.nb.add(self.settings_tab_outer, text="Settings & Maintenance")
        self.nb.add(self.log_tab, text="Processing Log")
        self._build_week_tab()
        self._build_files_tab()
        self._build_duplicates_tab()
        self._build_code_map_tab()
        self._build_store_tab()
        self._build_history_tab()
        self._build_warnings_tab()
        self._build_settings_tab()
        self._build_log_tab()

    def _build_week_tab(self):
        left = ttk.Frame(self.week_tab)
        left.pack(side="left", fill="y", padx=(0, 12))
        ttk.Label(left, text="Weeks", font=("Segoe UI", 11, "bold")).pack(anchor="w")
        ttk.Label(left, text="Create 54 report folders once per year, e.g. 2026-W01-Reports through 2026-W54-Reports.", wraplength=260).pack(anchor="w", pady=(0, 8))
        row = ttk.Frame(left)
        row.pack(fill="x", pady=6)
        ttk.Label(row, text="Year").pack(side="left")
        ttk.Entry(row, textvariable=self.year_var, width=8).pack(side="left", padx=4)
        ttk.Label(row, text="Week #").pack(side="left")
        ttk.Entry(row, textvariable=self.week_num_var, width=6).pack(side="left", padx=4)
        ttk.Button(left, text="Step 1A - Create This Week Folder", command=self._create_week).pack(fill="x", pady=4)
        ttk.Button(left, text="Step 1B - Create All 54 Week Folders", command=self._create_year_folders).pack(fill="x", pady=4)
        ttk.Separator(left).pack(fill="x", pady=10)
        ttk.Label(left, text="Existing Week Folders").pack(anchor="w")
        self.weeks_list = tk.Listbox(left, height=24, width=28)
        self.weeks_list.pack(fill="y", expand=False)
        self.weeks_list.bind("<<ListboxSelect>>", lambda _e: self._select_week_from_list())
        ttk.Button(left, text="Refresh Week List", command=self._refresh_all_views).pack(fill="x", pady=4)

        right = ttk.Frame(self.week_tab)
        right.pack(side="left", fill="both", expand=True)
        ttk.Label(right, textvariable=self.selected_week, font=("Segoe UI", 16, "bold")).pack(anchor="w")
        ttk.Label(right, text="Use the buttons below from top to bottom. Once a year, create all week folders and share them on OneDrive. The team drops reports into the relevant week folder; you then scan, tag, validate, and process.", wraplength=850).pack(anchor="w", pady=(0, 10))

        def step(parent, title, desc, btn_text, command):
            box = ttk.LabelFrame(parent, text=title, padding=10)
            box.pack(fill="x", pady=6)
            ttk.Label(box, text=desc, wraplength=850).pack(side="left", fill="x", expand=True)
            ttk.Button(box, text=btn_text, command=command).pack(side="right", padx=(12, 0))
            return box

        step(right, "Step 2 - Scan or add weekly reports", "If the team already uploaded files into the selected week folder, click Scan Folder. You can also manually add multiple reports; duplicates are parked for review.", "Scan Folder", self._sync_selected_week)
        step(right, "Optional - Add reports manually", "Select multiple Excel files from your PC. The app copies them into the selected week folder and auto-tags them where possible.", "Add Reports", self._add_files)
        step(right, "Step 3 - Review and fix tags", "Open the Files & Tags tab. Fix any red/error rows. Processing is blocked if files are untagged, unsupported, or duplicated.", "Review Tags", lambda: self.nb.select(self.files_tab))
        step(right, "Step 4 - Validate before processing", "Run a preflight check for wrong tags, duplicate tags, unsupported parsers, and missing expected reports.", "Validate Week", self._validate_selected_week)
        step(right, "Step 5 - Process selected week", "Generate the weekly Excel output named like 2026-W18.xlsx with only Master_RAW and Mapping_Issues sheets.", "Process Week", self._process_selected_week)
        step(right, "Maintenance - Clear cache", "Use this if parser logic changed, tags were corrected, or you want a clean reprocess. It deletes cached parsed files only; it does not delete reports or outputs.", "Clear Processor Cache", self._clear_cache)
        step(right, "Final Step - Build Master-Master RAW", "Append all generated weekly master files into one clean backend raw-data file. No dashboard sheets are generated here; dashboard/visualization will be handled later online.", "Build Master-Master RAW", self._build_master)
        ttk.Button(right, text="Open Selected Week Report Folder", command=self._open_selected_week_folder).pack(anchor="w", pady=10)
    def _build_files_tab(self):
        intro = ttk.LabelFrame(self.files_tab, text="Tag Review", padding=8)
        intro.pack(fill="x", pady=(0, 8))
        ttk.Label(intro, text="This is the control checkpoint before processing. Every enabled file must have the correct Retailer and Report Type. Red/error rows must be fixed first.", wraplength=1120).pack(anchor="w")
        bar = ttk.Frame(self.files_tab)
        bar.pack(fill="x")
        ttk.Label(bar, text="Selected Week:").pack(side="left")
        ttk.Label(bar, textvariable=self.selected_week, font=("Segoe UI", 10, "bold")).pack(side="left", padx=6)
        ttk.Button(bar, text="Step 2A - Scan Folder", command=self._sync_selected_week).pack(side="left", padx=4)
        ttk.Button(bar, text="Step 2B - Add Reports", command=self._add_files).pack(side="left", padx=4)
        ttk.Button(bar, text="Auto-Tag Selected", command=self._auto_tag_selected).pack(side="left", padx=4)
        ttk.Button(bar, text="Auto-Tag All", command=self._auto_tag_all).pack(side="left", padx=4)
        ttk.Button(bar, text="Edit Selected Tag", command=self._edit_selected_file).pack(side="left", padx=4)
        ttk.Button(bar, text="Remove Selected", command=self._remove_selected_file).pack(side="left", padx=4)
        ttk.Button(bar, text="Step 4 - Validate", command=self._validate_selected_week).pack(side="left", padx=4)
        ttk.Button(bar, text="Step 5 - Process", command=self._process_selected_week).pack(side="left", padx=4)
        ttk.Button(bar, text="Refresh", command=self._refresh_files_tree).pack(side="left", padx=4)
        cols = ("status", "file", "retailer", "type", "enabled", "hint", "original")
        self.files_tree = ttk.Treeview(self.files_tab, columns=cols, show="headings", selectmode="extended")
        widths = {"status": 140, "file": 260, "retailer": 90, "type": 90, "enabled": 70, "hint": 260, "original": 420}
        for c in cols:
            self.files_tree.heading(c, text=c)
            self.files_tree.column(c, width=widths.get(c, 120), anchor="w")
        self.files_tree.tag_configure("error", background="#ffd9d9")
        self.files_tree.tag_configure("warning", background="#fff4cc")
        self.files_tree.tag_configure("ok", background="#e8f6ea")
        self.files_tree.pack(fill="both", expand=True, pady=8)
        self.files_tree.bind("<Double-1>", lambda _e: self._edit_selected_file())
    def _build_duplicates_tab(self):
        intro = ttk.LabelFrame(self.duplicates_tab, text="Duplicate Upload Handling", padding=8)
        intro.pack(fill="x", pady=(0, 8))
        ttk.Label(intro, text="When the same file is uploaded again, or a file with the same name already exists, the app will not silently create copies. It parks the file here so you can remove it, replace the existing file, or add it under a new name.", wraplength=1120).pack(anchor="w")
        bar = ttk.Frame(self.duplicates_tab)
        bar.pack(fill="x")
        ttk.Label(bar, text="Selected Week:").pack(side="left")
        ttk.Label(bar, textvariable=self.selected_week, font=("Segoe UI", 10, "bold")).pack(side="left", padx=6)
        ttk.Button(bar, text="Refresh Duplicates", command=self._refresh_duplicates_tree).pack(side="left", padx=4)
        ttk.Button(bar, text="Scan Existing Duplicates", command=self._scan_existing_duplicates).pack(side="left", padx=4)
        ttk.Button(bar, text="Remove Selected Duplicates", command=self._remove_selected_duplicates).pack(side="left", padx=4)
        ttk.Button(bar, text="Replace Current With Selected", command=self._replace_with_selected_duplicate).pack(side="left", padx=4)
        ttk.Button(bar, text="Add Selected With New Name", command=self._add_duplicate_with_new_name).pack(side="left", padx=4)
        cols = ("id", "reason", "incoming", "existing", "stored", "detected", "status")
        self.duplicates_tree = ttk.Treeview(self.duplicates_tab, columns=cols, show="headings", selectmode="extended")
        widths = {"id": 80, "reason": 140, "incoming": 260, "existing": 260, "stored": 260, "detected": 170, "status": 100}
        for c in cols:
            self.duplicates_tree.heading(c, text=c)
            self.duplicates_tree.column(c, width=widths.get(c, 120), anchor="w")
        self.duplicates_tree.pack(fill="both", expand=True, pady=8)

    def _build_code_map_tab(self):
        top = ttk.Frame(self.code_map_tab)
        top.pack(fill="x")
        ttk.Button(top, text="Install/Import Code_Map.xlsx", command=self._import_code_map).pack(side="left", padx=4)
        ttk.Button(top, text="Refresh", command=self._refresh_code_map).pack(side="left", padx=4)
        ttk.Button(top, text="Add Code", command=self._add_code_map_row).pack(side="left", padx=4)
        ttk.Button(top, text="Edit Selected", command=self._edit_code_map_row).pack(side="left", padx=4)
        ttk.Button(top, text="Delete Selected", command=self._delete_code_map_row).pack(side="left", padx=4)
        ttk.Button(top, text="Open Code_Map.xlsx", command=self._open_code_map_file).pack(side="left", padx=4)

        filt = ttk.Frame(self.code_map_tab)
        filt.pack(fill="x", pady=6)
        ttk.Label(filt, text="Search").pack(side="left")
        e = ttk.Entry(filt, textvariable=self.cm_search, width=40)
        e.pack(side="left", padx=4)
        e.bind("<Return>", lambda _e: self._refresh_code_map())
        ttk.Label(filt, text="Retailer").pack(side="left", padx=(12, 2))
        ttk.Combobox(filt, textvariable=self.cm_retailer, values=[""] + RETAILERS + ["ANY"], width=14).pack(side="left", padx=4)
        ttk.Button(filt, text="Apply Filter", command=self._refresh_code_map).pack(side="left", padx=4)
        self.cm_summary = tk.StringVar(value="")
        ttk.Label(filt, textvariable=self.cm_summary).pack(side="left", padx=12)

        cols = ["Row_ID"] + REQUIRED_CODE_MAP_COLUMNS
        self.code_tree = ttk.Treeview(self.code_map_tab, columns=cols, show="headings")
        widths = {"Row_ID": 70, "Retailer": 90, "Retailer_Code": 170, "AMT_Code": 170, "AMT_Description": 300, "Retailer_Description": 360, "Match_Type": 120}
        for c in cols:
            self.code_tree.heading(c, text=c)
            self.code_tree.column(c, width=widths.get(c, 140), anchor="w")
        self.code_tree.pack(fill="both", expand=True, pady=8)
        self.code_tree.bind("<Double-1>", lambda _e: self._edit_code_map_row())

    def _build_warnings_tab(self):
        bar = ttk.Frame(self.warn_tab)
        bar.pack(fill="x")
        ttk.Button(bar, text="Refresh Warnings", command=self._refresh_warnings).pack(side="left")
        self.warn_text = tk.Text(self.warn_tab, height=30, wrap="word")
        self.warn_text.pack(fill="both", expand=True, pady=8)

    def _build_store_tab(self):
        intro = ttk.LabelFrame(self.store_tab, text="Store, Branch and City Key", padding=10)
        intro.pack(fill="x", pady=(0, 8))
        ttk.Label(intro, text="The app uses OutletKey.xlsx to convert store codes/names into clean Store_Name and City values. This feeds city/store dashboards and fixes rows like SDG Location, Virgin store 402, GS store columns, Jumbo Storecodes/Site, Eros storage locations, and NS store columns.", wraplength=1120).pack(anchor="w")
        bar = ttk.Frame(self.store_tab)
        bar.pack(fill="x", pady=6)
        ttk.Button(bar, text="Import/Replace OutletKey.xlsx", command=self._import_outlet_key).pack(side="left", padx=4)
        ttk.Button(bar, text="Open OutletKey.xlsx", command=self._open_outlet_key).pack(side="left", padx=4)
        ttk.Button(bar, text="Add Store Manually", command=self._add_store_mapping).pack(side="left", padx=4)
        ttk.Button(bar, text="Refresh Summary", command=self._refresh_store_summary).pack(side="left", padx=4)
        self.store_summary_text = tk.Text(self.store_tab, height=24, wrap="word")
        self.store_summary_text.pack(fill="both", expand=True, pady=8)
        self._refresh_store_summary()

    def _build_history_tab(self):
        intro = ttk.LabelFrame(self.history_tab, text="History & Forecast Signals", padding=10)
        intro.pack(fill="x", pady=(0, 8))
        ttk.Label(
            intro,
            text=(
                "Master-Master is now a clean aggregated backend raw-data file. "
                "Use this tab to search past history, identify stockout streaks, and review retailer performance. "
                "These signals will later feed the online/cloud dashboard and prediction layer."
            ),
            wraplength=1120,
        ).pack(anchor="w")
        controls = ttk.Frame(self.history_tab)
        controls.pack(fill="x", pady=6)
        ttk.Button(controls, text="Build Master-Master RAW", command=self._build_master).pack(side="left", padx=4)
        ttk.Button(controls, text="Refresh Insights", command=self._refresh_history_insights).pack(side="left", padx=4)
        ttk.Button(controls, text="Export History Insights", command=self._export_history_insights).pack(side="left", padx=4)
        ttk.Button(controls, text="Open Master-Master Folder", command=self._open_master_master_folder).pack(side="left", padx=4)
        search_row = ttk.Frame(self.history_tab)
        search_row.pack(fill="x", pady=6)
        ttk.Label(search_row, text="Item search").pack(side="left")
        self.history_search_var = tk.StringVar(value="")
        entry = ttk.Entry(search_row, textvariable=self.history_search_var, width=40)
        entry.pack(side="left", padx=4)
        entry.bind("<Return>", lambda _e: self._refresh_history_insights())
        ttk.Button(search_row, text="Search", command=self._refresh_history_insights).pack(side="left", padx=4)
        self.history_text = tk.Text(self.history_tab, height=26, wrap="word")
        self.history_text.pack(fill="both", expand=True, pady=8)
        self._refresh_history_insights()

    def _refresh_history_insights(self):
        if not hasattr(self, "history_text"):
            return
        self.history_text.delete("1.0", "end")
        try:
            term = self.history_search_var.get().strip() if hasattr(self, "history_search_var") else ""
            perf = retailer_performance(self.root_path).head(15)
            items = search_items(self.root_path, term=term).head(20)
            stockouts = stockout_analysis(self.root_path, term=term).head(20)
            self.history_text.insert("end", "RETAILER PERFORMANCE\n")
            self.history_text.insert("end", perf.to_string(index=False) if not perf.empty else "No master history found. Build Master-Master first.")
            self.history_text.insert("end", "\n\nITEM HISTORY SEARCH\n")
            self.history_text.insert("end", items.to_string(index=False) if not items.empty else "No matching items found.")
            self.history_text.insert("end", "\n\nSTOCKOUT STREAKS / FORECAST SIGNALS\n")
            self.history_text.insert("end", stockouts.to_string(index=False) if not stockouts.empty else "No stockout streaks found for current search/history.")
            self.history_text.insert("end", "\n\nNotes:\n- Stockout streak = consecutive weeks where retailer-level stock is zero or below.\n- Sales_During_Stockout shows missed/urgent demand signal during that streak.\n- Later, the cloud dashboard can convert these into charts, alerts, and simple forecasts.\n")
        except Exception as exc:
            self.history_text.insert("end", f"Could not load insights: {exc}")

    def _export_history_insights(self):
        try:
            out = export_history_insights(self.root_path)
            messagebox.showinfo("Export complete", f"Created History_Insights.xlsx:\n{out}")
        except Exception as exc:
            messagebox.showerror("Export failed", str(exc))

    def _import_outlet_key(self):
        import shutil
        src = filedialog.askopenfilename(title="Select OutletKey.xlsx", filetypes=[("Excel files", "*.xlsx *.xlsm *.xls")])
        if not src:
            return
        try:
            target = outlet_key_path(self.root_path)
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, target)
            messagebox.showinfo("Outlet key imported", f"Imported to {target}")
            self._refresh_store_summary()
        except Exception as exc:
            messagebox.showerror("Import failed", str(exc))

    def _open_outlet_key(self):
        try:
            p = ensure_outlet_key(self.root_path)
            if p and p.exists():
                os.startfile(p)
            else:
                messagebox.showwarning("Missing OutletKey", "OutletKey.xlsx was not found.")
        except Exception as exc:
            messagebox.showerror("Open failed", str(exc))

    def _add_store_mapping(self):
        try:
            p = ensure_outlet_key(self.root_path)
            if not p:
                messagebox.showerror("Outlet key", "Could not create OutletKey.xlsx")
                return
            dlg = StoreMapDialog(self)
            self.wait_window(dlg)
            if not dlg.result:
                return
            try:
                df = pd.read_excel(p, sheet_name="Outlet Key", dtype=object)
            except Exception:
                df = pd.DataFrame(columns=["Account", "AC Outlet naming", "Outlet name", "City", "Tier"])
            for c in ["Account", "AC Outlet naming", "Outlet name", "City", "Tier"]:
                if c not in df.columns:
                    df[c] = ""
            df = pd.concat([df, pd.DataFrame([dlg.result])], ignore_index=True)
            df = df.drop_duplicates(subset=["Account", "AC Outlet naming", "Outlet name"], keep="last")
            with pd.ExcelWriter(p, engine="openpyxl") as writer:
                df[["Account", "AC Outlet naming", "Outlet name", "City", "Tier"]].to_excel(writer, sheet_name="Outlet Key", index=False)
            self._refresh_store_summary()
            messagebox.showinfo("Store added", "OutletKey.xlsx updated. Reprocess the week or rebuild Master-Master to apply it.")
        except Exception as exc:
            messagebox.showerror("Add store failed", str(exc))

    def _refresh_store_summary(self):
        if not hasattr(self, "store_summary_text"):
            return
        self.store_summary_text.delete("1.0", "end")
        try:
            df = load_outlet_key(self.root_path)
            if df.empty:
                self.store_summary_text.insert("end", "No OutletKey.xlsx loaded yet. Import it from this tab or put it under 00_Master_Code_Map.\n")
                return
            self.store_summary_text.insert("end", f"Outlet key loaded: {len(df):,} rows\n\n")
            summary = df.groupby(["Account", "City"], dropna=False).size().reset_index(name="Stores").sort_values(["Account", "City"])
            self.store_summary_text.insert("end", summary.to_string(index=False))
        except Exception as exc:
            self.store_summary_text.insert("end", f"Could not load outlet key: {exc}")

    def _open_master_master_folder(self):
        from weekly_report_app.core.paths import master_combined_dir
        try:
            p = master_combined_dir(self.root_path)
            p.mkdir(parents=True, exist_ok=True)
            os.startfile(p)
        except Exception as exc:
            messagebox.showerror("Open failed", str(exc))

    def _build_settings_tab(self):
        header = ttk.LabelFrame(self.settings_tab, text="System Settings", padding=12)
        header.pack(fill="x", pady=(0, 10))
        ttk.Label(
            header,
            text=(
                "This tab is for maintenance only. Normal users should follow tabs 1 to 4. "
                "Technical files such as manifests, cache, and duplicate parking are stored in hidden .amt_app "
                "so weekly report folders stay clean and readable."
            ),
            wraplength=1050,
        ).pack(anchor="w")

        folders = ttk.LabelFrame(self.settings_tab, text="Folder Layout", padding=12)
        folders.pack(fill="x", pady=6)
        ttk.Label(folders, text="Visible folders: 00_Master_Code_Map, 01_Weekly_Report_Folders, 02_Master_Weekly_Reports, 03_Master_Master").pack(anchor="w")
        ttk.Label(folders, text="Hidden app data: .amt_app/cache, .amt_app/metadata, .amt_app/duplicate_uploads, .amt_app/config").pack(anchor="w", pady=(4, 0))

        actions = ttk.LabelFrame(self.settings_tab, text="Maintenance Actions", padding=12)
        actions.pack(fill="x", pady=6)
        ttk.Button(actions, text="Clear Processor Cache", command=self._clear_cache).pack(side="left", padx=4)
        ttk.Button(actions, text="Open Master Folder", command=self._open_master_folder).pack(side="left", padx=4)
        ttk.Button(actions, text="Open Code Map in Excel", command=self._open_code_map_file).pack(side="left", padx=4)
        ttk.Button(actions, text="Refresh All Views", command=self._refresh_all_views).pack(side="left", padx=4)

    def _build_log_tab(self):
        self.log_text = tk.Text(self.log_tab, height=32, wrap="word")
        self.log_text.pack(fill="both", expand=True)

    def _log(self, message: str):
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")
        self.update_idletasks()

    def _open_master_folder(self):
        try:
            os.startfile(str(self.root_path))
        except Exception as exc:
            messagebox.showerror("Open folder failed", str(exc))

    def _browse_master(self):
        p = filedialog.askdirectory(title="Select top-level Weekly Reports folder")
        if p:
            self.master_folder.set(p)
            self._refresh_all_views()

    def _init_folder(self):
        try:
            ensure_config_files(self.root_path)
            summary = code_map_summary(self.root_path)
            messagebox.showinfo("Ready", f"Folder structure initialized.\nCode_Map rows: {summary['rows']:,}")
            self._refresh_all_views()
        except Exception as exc:
            messagebox.showerror("Error", str(exc))

    def _create_week(self):
        try:
            m = create_week(self.root_path, self.year_var.get(), self.week_num_var.get())
            self.selected_week.set(m.week_id)
            self._refresh_all_views()
            messagebox.showinfo("Week folder ready", f"Ready: {m.week_id}\n\nTeam can upload raw reports directly into this folder.")
        except Exception as exc:
            messagebox.showerror("Error", str(exc))

    def _create_year_folders(self):
        year = int(self.year_var.get())
        if not messagebox.askyesno("Create 54 week folders", f"Create/open folders {year}-W01-Reports through {year}-W54-Reports?\n\nThis is safe to run again; existing folders will be skipped."):
            return
        try:
            result = create_year_week_folders(self.root_path, year, 54)
            self._refresh_all_views()
            messagebox.showinfo("Year folders ready", f"Created: {result['created']}\nAlready existed: {result['existing']}\n\nShare 01_Weekly_Report_Folders on OneDrive for the team to upload reports into the correct week folder.")
        except Exception as exc:
            messagebox.showerror("Error", str(exc))

    def _sync_selected_week(self):
        week_id = self.selected_week.get()
        if not week_id:
            messagebox.showwarning("No week", "Create or select a week first.")
            return
        try:
            result = sync_week_folder_files(self.root_path, week_id, auto_tag=True)
            self._refresh_files_tree()
            self._refresh_duplicates_tree()
            self._refresh_warnings()
            self.nb.select(self.files_tab)
            messagebox.showinfo("Folder scanned", f"Added new files to manifest: {result['added']}\nRemoved missing files from manifest: {result['removed_missing']}\n\nReview and fix tags before processing.")
        except Exception as exc:
            messagebox.showerror("Scan error", str(exc))

    def _refresh_weeks(self):
        self.weeks_list.delete(0, "end")
        for w in list_weeks(self.root_path):
            self.weeks_list.insert("end", w)

    def _select_week_from_list(self):
        sel = self.weeks_list.curselection()
        if not sel:
            return
        self.selected_week.set(self.weeks_list.get(sel[0]))
        self._refresh_files_tree()
        self._refresh_duplicates_tree()

    def _file_row_status(self, f, duplicate_keys: set[tuple[str, str]]) -> tuple[str, str, str]:
        if not f.enabled:
            return "Disabled", "warning", "Disabled files are ignored"
        if not f.retailer or not f.report_type:
            return "ERROR: untagged", "error", "Select retailer and report type"
        if (f.retailer, f.report_type) not in PARSER_REGISTRY:
            return "ERROR: unsupported", "error", "No parser exists for this tag"
        if (f.retailer, f.report_type) in duplicate_keys:
            return "ERROR: duplicate", "error", "Same retailer/report type appears more than once"
        return "OK", "ok", "Ready"

    def _refresh_files_tree(self):
        for i in self.files_tree.get_children():
            self.files_tree.delete(i)
        week_id = self.selected_week.get()
        if not week_id:
            return
        try:
            manifest = load_manifest(self.root_path, week_id)
            counts = {}
            for f in manifest.files:
                if f.enabled and f.retailer and f.report_type:
                    key = (f.retailer, f.report_type)
                    counts[key] = counts.get(key, 0) + 1
            duplicate_keys = {k for k, v in counts.items() if v > 1}
            for f in manifest.files:
                status, tag, hint = self._file_row_status(f, duplicate_keys)
                self.files_tree.insert("", "end", iid=f.file_name, values=(status, f.file_name, f.retailer, f.report_type, str(f.enabled), hint, f.original_name), tags=(tag,))
        except Exception as exc:
            self._log(f"Could not refresh files: {exc}")

    def _add_files(self):
        week_id = self.selected_week.get()
        if not week_id:
            messagebox.showwarning("No week", "Create or select a week first.")
            return
        paths = filedialog.askopenfilenames(title="Add weekly report files", filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")])
        if not paths:
            return
        added = 0
        duplicates = 0
        needs_review = 0
        for p in paths:
            pth = Path(p)
            retailer, rt, note = guess_file_tag(pth)
            if not retailer or not rt or (retailer, rt) not in PARSER_REGISTRY:
                needs_review += 1
            status, obj = add_file_to_week_checked(self.root_path, week_id, pth, retailer, rt, True)
            if status == "added":
                self._log(f"Added {pth.name}: {retailer or 'UNKNOWN'} / {rt or 'UNKNOWN'} ({note})")
                added += 1
            else:
                self._log(f"Duplicate parked {pth.name}: {obj.reason} vs {obj.existing_file}")
                duplicates += 1
        self._refresh_files_tree()
        self._refresh_duplicates_tree()
        self._refresh_warnings()
        self.nb.select(self.files_tab if added else self.duplicates_tab)
        msg = f"Added {added} file(s). Review the Files & Tags table before processing."
        if duplicates:
            msg += f"\n\n{duplicates} duplicate file(s) were not added. Check the Duplicate Uploads tab to remove, replace, or rename them."
        if needs_review:
            msg += f"\n\n{needs_review} file(s) need manual tag review. They are highlighted in red/yellow."
        messagebox.showinfo("Reports added", msg)

    def _edit_selected_file(self):
        week_id = self.selected_week.get()
        sel = self.files_tree.selection()
        if not week_id or not sel:
            return
        file_name = sel[0]
        vals = self.files_tree.item(file_name, "values")
        dlg = TagDialog(self, f"Edit {file_name}", retailer=vals[2], report_type=vals[3], enabled=(vals[4] == "True"))
        self.wait_window(dlg)
        if dlg.result:
            retailer, rt, enabled = dlg.result
            update_manifest_file(self.root_path, week_id, file_name, retailer, rt, enabled)
            self._refresh_files_tree()
            self._refresh_warnings()

    def _remove_selected_file(self):
        week_id = self.selected_week.get()
        sel = self.files_tree.selection()
        if not week_id or not sel:
            return
        delete_source = messagebox.askyesno("Remove file(s)", f"Remove {len(sel)} selected report(s) from the week and delete copied source file(s)?")
        for file_name in sel:
            remove_manifest_file(self.root_path, week_id, file_name, delete_source=delete_source)
        self._refresh_files_tree()
        self._refresh_duplicates_tree()
        self._refresh_warnings()

    def _auto_tag_file(self, file_name: str) -> None:
        week_id = self.selected_week.get()
        if not week_id:
            return
        path = source_files_dir(self.root_path, week_id) / file_name
        retailer, rt, note = guess_file_tag(path)
        if retailer or rt:
            # Preserve enabled=True when retagging; the user can disable manually through Edit.
            update_manifest_file(self.root_path, week_id, file_name, retailer, rt, True)
            self._log(f"Auto-tagged {file_name}: {retailer or 'UNKNOWN'} / {rt or 'UNKNOWN'} ({note})")
        else:
            self._log(f"Could not auto-tag {file_name}: {note}")

    def _auto_tag_selected(self):
        sel = self.files_tree.selection()
        if not sel:
            messagebox.showwarning("No file", "Select one or more rows first.")
            return
        for file_name in sel:
            self._auto_tag_file(file_name)
        self._refresh_files_tree()
        self._refresh_warnings()

    def _auto_tag_all(self):
        week_id = self.selected_week.get()
        if not week_id:
            messagebox.showwarning("No week", "Create or select a week first.")
            return
        manifest = load_manifest(self.root_path, week_id)
        for f in manifest.files:
            self._auto_tag_file(f.file_name)
        self._refresh_files_tree()
        self._refresh_warnings()

    def _show_validation_popup(self, validation: dict, title: str = "Validation"):
        errors = validation.get("errors", [])
        warnings = validation.get("warnings", [])
        text = []
        if errors:
            text.append("ERRORS - fix these before processing:")
            text.extend([f"- {x}" for x in errors[:30]])
            if len(errors) > 30:
                text.append(f"...and {len(errors)-30} more error(s)")
        if warnings:
            if text:
                text.append("")
            text.append("WARNINGS - review if needed:")
            text.extend([f"- {x}" for x in warnings[:30]])
            if len(warnings) > 30:
                text.append(f"...and {len(warnings)-30} more warning(s)")
        if not text:
            text = ["No blocking errors. Tags look ready for processing."]
        messagebox.showinfo(title, "\n".join(text))

    def _validate_selected_week(self):
        week_id = self.selected_week.get()
        if not week_id:
            messagebox.showwarning("No week", "Create or select a week first.")
            return
        sync_week_folder_files(self.root_path, week_id, auto_tag=True)
        validation = validate_week_manifest(self.root_path, week_id)
        self._show_validation_popup(validation, title="Week validation")
        self._refresh_files_tree()
        self._refresh_warnings()
        if validation.get("errors"):
            self.nb.select(self.files_tab)
        elif validation.get("warnings"):
            self.nb.select(self.warn_tab)

    def _open_selected_week_folder(self):
        week_id = self.selected_week.get()
        if not week_id:
            messagebox.showwarning("No week", "Create or select a week first.")
            return
        folder = source_files_dir(self.root_path, week_id)
        folder.mkdir(parents=True, exist_ok=True)
        os.startfile(folder)

    def _process_selected_week(self):
        week_id = self.selected_week.get()
        if not week_id:
            messagebox.showwarning("No week", "Create or select a week first.")
            return
        sync_week_folder_files(self.root_path, week_id, auto_tag=True)
        validation = validate_week_manifest(self.root_path, week_id)
        if validation.get("errors"):
            self._show_validation_popup(validation, title="Cannot process yet")
            self.nb.select(self.files_tab)
            return
        if validation.get("warnings"):
            if not messagebox.askyesno("Warnings found", "There are missing/disabled report warnings. Continue processing anyway?\n\n" + "\n".join(validation["warnings"][:12])):
                self.nb.select(self.warn_tab)
                return
        def worker():
            try:
                res = process_week(self.root_path, week_id, progress=self._log)
                self._log(f"Done {week_id}: Master rows={res.master_rows:,}, Mapping issues={res.mapping_issue_rows:,}")
                self._refresh_warnings()
                self._refresh_files_tree()
                messagebox.showinfo("Done", f"Created {res.output_path}")
            except Exception as exc:
                messagebox.showerror("Processing error", str(exc))
        threading.Thread(target=worker, daemon=True).start()

    def _process_all_weeks(self):
        def worker():
            try:
                results = process_all_weeks(self.root_path, progress=self._log)
                self._log(f"Processed {len(results)} week(s).")
                self._refresh_warnings()
                messagebox.showinfo("Done", f"Processed {len(results)} week(s).")
            except Exception as exc:
                messagebox.showerror("Processing error", str(exc))
        threading.Thread(target=worker, daemon=True).start()

    def _build_master(self):
        def worker():
            try:
                out = build_master_all_weeks(self.root_path, progress=self._log)
                messagebox.showinfo("Done", f"Created clean Master-Master RAW backend file:\n{out}")
            except Exception as exc:
                messagebox.showerror("Build error", str(exc))
        threading.Thread(target=worker, daemon=True).start()

    def _refresh_duplicates_tree(self):
        if not hasattr(self, "duplicates_tree"):
            return
        for i in self.duplicates_tree.get_children():
            self.duplicates_tree.delete(i)
        week_id = self.selected_week.get()
        if not week_id:
            return
        try:
            for r in load_duplicates(self.root_path, week_id):
                self.duplicates_tree.insert("", "end", iid=r.duplicate_id, values=(r.duplicate_id, r.reason, r.original_name, r.existing_file, r.stored_name, r.detected_at, r.status))
        except Exception as exc:
            self._log(f"Could not refresh duplicates: {exc}")

    def _scan_existing_duplicates(self):
        week_id = self.selected_week.get()
        if not week_id:
            messagebox.showwarning("No week", "Create or select a week first.")
            return
        if not messagebox.askyesno("Scan duplicates", "Scan the selected week's source_files folder for already duplicated files and move extra copies into the Duplicate Uploads holding area?"):
            return
        try:
            count = scan_and_park_existing_duplicates(self.root_path, week_id)
            self._refresh_files_tree()
            self._refresh_duplicates_tree()
            self._refresh_warnings()
            messagebox.showinfo("Duplicate scan complete", f"Parked {count} duplicate source file(s).")
        except Exception as exc:
            messagebox.showerror("Duplicate scan error", str(exc))

    def _remove_selected_duplicates(self):
        week_id = self.selected_week.get()
        sel = self.duplicates_tree.selection() if hasattr(self, "duplicates_tree") else []
        if not week_id or not sel:
            return
        if not messagebox.askyesno("Remove duplicates", f"Remove {len(sel)} duplicate upload(s) from the duplicate holding area?"):
            return
        for dup_id in sel:
            remove_duplicate(self.root_path, week_id, dup_id, delete_stored=True)
        self._refresh_duplicates_tree()

    def _replace_with_selected_duplicate(self):
        week_id = self.selected_week.get()
        sel = self.duplicates_tree.selection() if hasattr(self, "duplicates_tree") else []
        if not week_id or len(sel) != 1:
            messagebox.showwarning("Select one duplicate", "Select exactly one duplicate row to replace the current source file.")
            return
        dup_id = sel[0]
        if not messagebox.askyesno("Replace current", "Replace the existing source file with this duplicate upload? This keeps the same manifest tag."):
            return
        try:
            replace_existing_with_duplicate(self.root_path, week_id, dup_id)
            self._refresh_duplicates_tree()
            self._refresh_files_tree()
            self._refresh_warnings()
        except Exception as exc:
            messagebox.showerror("Replace error", str(exc))

    def _add_duplicate_with_new_name(self):
        week_id = self.selected_week.get()
        sel = self.duplicates_tree.selection() if hasattr(self, "duplicates_tree") else []
        if not week_id or len(sel) != 1:
            messagebox.showwarning("Select one duplicate", "Select exactly one duplicate row to add with a new name.")
            return
        dup_id = sel[0]
        vals = self.duplicates_tree.item(dup_id, "values")
        original = vals[2] if vals else "report.xlsx"
        dlg = TagDialog(self, f"Tag duplicate {original}")
        self.wait_window(dlg)
        if not dlg.result:
            return
        retailer, rt, enabled = dlg.result
        # Simple modal for new file name.
        name_win = tk.Toplevel(self)
        name_win.title("New file name")
        name_var = tk.StringVar(value=original)
        ttk.Label(name_win, text="New unique file name").pack(padx=10, pady=8, anchor="w")
        ttk.Entry(name_win, textvariable=name_var, width=60).pack(padx=10, pady=8)
        result = {"ok": False}
        def ok():
            result["ok"] = True
            name_win.destroy()
        ttk.Button(name_win, text="Add", command=ok).pack(pady=10)
        name_win.grab_set()
        self.wait_window(name_win)
        if not result["ok"]:
            return
        try:
            add_duplicate_as_renamed_file(self.root_path, week_id, dup_id, name_var.get(), retailer, rt, enabled)
            self._refresh_duplicates_tree()
            self._refresh_files_tree()
            self._refresh_warnings()
        except Exception as exc:
            messagebox.showerror("Add duplicate error", str(exc))

    def _clear_cache(self):
        if not messagebox.askyesno("Clear cache", "Delete all cached parsed report data? This will force the next processing run to read the Excel files again."):
            return
        try:
            count = clear_cache(self.root_path)
            messagebox.showinfo("Cache cleared", f"Deleted {count:,} cached file(s).")
            self._log(f"Cleared processor cache: {count:,} file(s).")
        except Exception as exc:
            messagebox.showerror("Cache error", str(exc))

    def _refresh_warnings(self):
        self.warn_text.delete("1.0", "end")
        try:
            warnings = warnings_all_weeks(self.root_path)
            if not warnings:
                self.warn_text.insert("end", "No warnings.\n")
            else:
                self.warn_text.insert("end", "\n".join(warnings))
        except Exception as exc:
            self.warn_text.insert("end", f"Could not load warnings: {exc}")

    def _import_code_map(self):
        p = filedialog.askopenfilename(title="Select Code_Map.xlsx", filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")])
        if not p:
            return
        try:
            target = replace_code_map_from_file(self.root_path, Path(p))
            messagebox.showinfo("Imported", f"Code map installed:\n{target}")
            self._refresh_code_map()
        except Exception as exc:
            messagebox.showerror("Import error", str(exc))

    def _open_code_map_file(self):
        try:
            path = ensure_code_map(self.root_path)
            os.startfile(path)
        except Exception as exc:
            messagebox.showerror("Error", str(exc))

    def _refresh_code_map(self):
        for i in self.code_tree.get_children():
            self.code_tree.delete(i)
        try:
            rows = search_code_map(self.root_path, self.cm_search.get(), self.cm_retailer.get(), limit=2000)
            for r in rows:
                vals = [r.get("Row_ID", "")] + [r.get(c, "") for c in REQUIRED_CODE_MAP_COLUMNS]
                self.code_tree.insert("", "end", iid=str(r.get("Row_ID", "")), values=vals)
            summary = code_map_summary(self.root_path)
            self.cm_summary.set(f"Showing {len(rows):,} / {summary['rows']:,} rows | Duplicates: {summary['duplicate_key_rows']:,}")
        except Exception as exc:
            self.cm_summary.set(f"Could not load code map: {exc}")

    def _selected_code_row(self) -> dict | None:
        sel = self.code_tree.selection()
        if not sel:
            return None
        vals = self.code_tree.item(sel[0], "values")
        if not vals:
            return None
        row = {"Row_ID": int(vals[0])}
        for i, col in enumerate(REQUIRED_CODE_MAP_COLUMNS, start=1):
            row[col] = vals[i]
        return row

    def _add_code_map_row(self):
        dlg = CodeMapDialog(self, "Add Code Mapping")
        self.wait_window(dlg)
        if dlg.result:
            try:
                add_mapping(self.root_path, dlg.result)
                self._refresh_code_map()
                self._refresh_warnings()
            except Exception as exc:
                messagebox.showerror("Add error", str(exc))

    def _edit_code_map_row(self):
        row = self._selected_code_row()
        if not row:
            messagebox.showwarning("No row", "Select a code-map row first.")
            return
        dlg = CodeMapDialog(self, f"Edit Mapping Row {row['Row_ID']}", initial=row)
        self.wait_window(dlg)
        if dlg.result:
            try:
                update_mapping(self.root_path, int(row["Row_ID"]), dlg.result)
                self._refresh_code_map()
                self._refresh_warnings()
            except Exception as exc:
                messagebox.showerror("Edit error", str(exc))

    def _delete_code_map_row(self):
        row = self._selected_code_row()
        if not row:
            messagebox.showwarning("No row", "Select a code-map row first.")
            return
        if not messagebox.askyesno("Delete mapping", f"Delete mapping row {row['Row_ID']}?\n{row.get('Retailer')} | {row.get('Retailer_Code')}"):
            return
        try:
            delete_mapping(self.root_path, int(row["Row_ID"]))
            self._refresh_code_map()
            self._refresh_warnings()
        except Exception as exc:
            messagebox.showerror("Delete error", str(exc))

    def _refresh_all_views(self):
        try:
            ensure_config_files(self.root_path)
        except Exception:
            pass
        self._refresh_weeks()
        self._refresh_files_tree()
        self._refresh_duplicates_tree()
        self._refresh_warnings()
        try:
            self._refresh_code_map()
        except Exception:
            pass


def main():
    app = WeeklyReportApp()
    app.mainloop()
