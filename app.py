"""
EfficientToolKit — Desktop Application
CA Pranav P Tulshyan | PP Tulshyan & Co
"""
from __future__ import annotations
import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog
import threading, os, sys, shutil, datetime, webbrowser
from pathlib import Path

# ── bootstrap path ────────────────────────────────────────────────────────────
_ROOT = os.path.dirname(os.path.abspath(__file__))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

# ── license manager ───────────────────────────────────────────────────────────
from core.license_manager import (
    check_app_state, load_config, save_config,
    load_license, save_license, delete_license, delete_config,
    validate_otp, validate_activation_code,
    create_trial_license, upgrade_to_professional,
    hash_password, verify_password,
    days_remaining, is_subscription_active, license_exists,
    DUMMY_OTP, DUMMY_ACTIVATION_CODE,
    DEV_NAME, DEV_FIRM, DEV_EMAIL, DEV_PHONE, DEV_WEBSITE,
    TRIAL_DAYS, PROFESSIONAL_MONTHS, APPDATA_DIR,
)

_IST = datetime.timezone(datetime.timedelta(hours=5, minutes=30))

_SOCIAL = [
    ("Instagram",  "https://www.instagram.com/efficient_corporates/"),
    ("YouTube",    "https://www.youtube.com/c/efficientcorporates"),
    ("X (Twitter)","https://x.com/EfficientCorp"),
    ("LinkedIn",   "https://www.linkedin.com/company/74704211/"),
]
_WEBSITE_URL = "https://efficientcorporates.in"

# ── appearance ────────────────────────────────────────────────────────────────
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

# ── constants ─────────────────────────────────────────────────────────────────
APP_TITLE   = "EfficientToolKit"
APP_VERSION = "1.0.0"

DEV = dict(
    name    = "CA Pranav P Tulshyan",
    firm    = "PP Tulshyan & Co",
    email   = "PPtulshyan@gmail.com",
    mobile  = "+91-7464098001",
    website = "efficientcorporates.in",
)

# ── output helpers ────────────────────────────────────────────────────────────
def _default_out(tool_name: str) -> str:
    ts  = datetime.datetime.now().strftime("%Y-%m-%d-%H%M%S")
    cfg = load_config()
    custom = cfg.get("default_output_folder", "").strip()
    base = Path(custom) if (custom and Path(custom).is_dir()) else (
        Path.home() / "Desktop" / "EfficientToolKitOutput")
    out = base / tool_name / ts
    out.mkdir(parents=True, exist_ok=True)
    return str(out)


def _relocate(result: dict, out_dir: str, tool_name: str) -> dict:
    if result.get("status") != "Success":
        return result
    target = out_dir.strip() if out_dir and out_dir.strip() else _default_out(tool_name)
    os.makedirs(target, exist_ok=True)
    raw = result.get("output")
    if not raw:
        result["output_dir"] = target
        return result
    items = [raw] if isinstance(raw, str) else list(raw or [])
    moved: list[str] = []
    for f in items:
        if f and os.path.isfile(str(f)):
            try:
                moved.append(shutil.move(str(f), target))
            except Exception:
                moved.append(str(f))
    result["output"] = moved[0] if isinstance(raw, str) else moved
    result["output_dir"] = target
    return result


# ── safe imports ──────────────────────────────────────────────────────────────
def _si(module: str, *names: str) -> dict:
    try:
        m = __import__(module, fromlist=names)
        return {n: getattr(m, n, None) for n in names}
    except Exception:
        return {n: None for n in names}

_E  = _si("filetools.excel_tools",
           "combine_csv_files", "combine_csv_files_old",
           "csv_to_xlsx", "csv_to_xlsx_bulk",
           "xlsx_to_csv", "xlsx_to_csv_bulk",
           "combine_excel", "combine_excel_sheets_bulk",
           "split_excel", "convert_xls_to_xlsx", "convert_xls_to_xlsx_bulk",
           "bulk_mail_merge", "combine_text_files_bulk")
_P  = _si("filetools.pdf_tools",
           "split_pdf", "split_pdf_custom_range", "split_pdf_by_number", "split_pdf_by_pages",
           "combine_pdf", "sort_pdf", "sort_pdf_bulk",
           "encrypt_pdf", "encrypt_pdf_bulk",
           "decrypt_pdf", "decrypt_pdf_bulk",
           "word_to_pdf", "word_to_pdf_bulk")
_GJ = _si("gst_tools.gstr_json_excel",
           "gstr1_to_excel", "gstr1_to_excel_bulk",
           "gstr2b_to_excel", "gstr2b_to_excel_bulk")
_G2A = _si("gst_tools.combine_excel_gstr2a", "gstr2a_merge")
_G2B = _si("gst_tools.combine_excel_gstr2b", "gstr2b_merge")
_RC  = _si("gst_tools.gst_pr_reco", "reco_itr_2a")
_FE  = _si("filetools.file_explorer_tools",
           "walk_folder", "create_folders_bulk", "rename_files_bulk",
           "auto_sort_files", "find_duplicates")
_DT  = _si("filetools.doc_tools", "merge_docx_files")

try:
    from filetools.file_explorer_tools import DEFAULT_CATEGORIES as _DEFAULT_CATEGORIES
except Exception:
    _DEFAULT_CATEGORIES = {"Excel": [".xlsx", ".csv"], "PDF": [".pdf"], "Word": [".docx"]}


# ── runners ───────────────────────────────────────────────────────────────────
_NA = {"status": "Failure",
       "message": "Backend module unavailable. Check that all dependencies are installed."}

def _f(d, k):            return d.get(k)
def _g(p, k, dv=""):     return p.get(k, dv)

# Excel & CSV
def _r_ccsv(fs, p, _):
    fn = _f(_E, "combine_csv_files")
    return fn(fs) if fn else _NA

def _r_ccsv_old(fs, p, _):
    fn = _f(_E, "combine_csv_files_old")
    return fn(fs) if fn else _NA

def _r_c2x(fs, p, _):
    if len(fs) == 1:
        fn = _f(_E, "csv_to_xlsx")
        return fn(fs[0]) if fn else _NA
    fn = _f(_E, "csv_to_xlsx_bulk")
    return fn(fs) if fn else _NA

def _r_x2c(fs, p, _):
    if len(fs) == 1:
        fn = _f(_E, "xlsx_to_csv")
        return fn(fs[0]) if fn else _NA
    fn = _f(_E, "xlsx_to_csv_bulk")
    return fn(fs) if fn else _NA

def _r_cxl(fs, p, _):
    fn = _f(_E, "combine_excel")
    if not fn: return _NA
    mode  = _g(p, "mode", "file")
    sheet = int(_g(p, "sheet", "0") or 0)
    if mode == "sheets":
        if len(fs) != 1:
            return {"status": "Failure", "message": "Sheets mode: select exactly 1 Excel file."}
        return fn(fs[0], mode="sheets", sheet=sheet)
    return fn(fs, mode="file", sheet=sheet)

def _r_cxlb(fs, p, _):
    fn = _f(_E, "combine_excel_sheets_bulk")
    return fn(fs, sheet=int(_g(p, "sheet", "0") or 0)) if fn else _NA

def _r_sxl(fs, p, _):
    fn = _f(_E, "split_excel")
    if not fn: return _NA
    cols = _g(p, "cols", "").strip()
    if not cols:
        return {"status": "Failure", "message": "Column name is required."}
    return fn(fs[0], cols=cols, sheet=int(_g(p, "sheet", "0") or 0), mode=_g(p, "mode", "file"))

def _r_xls(fs, p, _):
    if len(fs) == 1:
        fn = _f(_E, "convert_xls_to_xlsx")
        return fn(fs[0]) if fn else _NA
    fn = _f(_E, "convert_xls_to_xlsx_bulk")
    return fn(fs) if fn else _NA

def _r_mm(fs, p, _):
    fn = _f(_E, "bulk_mail_merge")
    if not fn: return _NA
    if len(fs) < 2:
        return {"status": "Failure", "message": "File 1 = Excel (.xlsx) · File 2 = Word template (.docx)"}
    return fn(list(fs[:2]))

def _r_txt(fs, p, _):
    fn = _f(_E, "combine_text_files_bulk")
    return fn(fs) if fn else _NA

# PDF
def _r_spdf(fs, p, _):
    fn = _f(_P, "split_pdf")
    if not fn: return _NA
    return fn(fs[0],
              split_type=_g(p, "split_type", "page_wise"),
              split_set=int(_g(p, "split_set", "1") or 1))

def _r_spdf_rng(fs, p, _):
    fn = _f(_P, "split_pdf_custom_range")
    if not fn: return _NA
    rng = _g(p, "ranges_input", "").strip()
    if not rng:
        return {"status": "Failure", "message": "Enter page ranges, e.g. 1-3,5-7"}
    return fn(fs, rng)

def _r_spdf_n(fs, p, _):
    fn = _f(_P, "split_pdf_by_number")
    return fn(fs, int(_g(p, "num_pdfs", "2") or 2)) if fn else _NA

def _r_spdf_pg(fs, p, _):
    fn = _f(_P, "split_pdf_by_pages")
    return fn(fs, int(_g(p, "pages_per_pdf", "10") or 10)) if fn else _NA

def _r_cpdf(fs, p, _):
    fn = _f(_P, "combine_pdf")
    return fn(fs, odd_even=bool(p.get("odd_even"))) if fn else _NA

def _r_sort(fs, p, _):
    if len(fs) > 1:
        fn = _f(_P, "sort_pdf_bulk")
        return fn(fs) if fn else _NA
    fn = _f(_P, "sort_pdf")
    return fn(fs[0]) if fn else _NA

def _r_enc(fs, p, _):
    pw = _g(p, "password", "").strip()
    if not pw:
        return {"status": "Failure", "message": "Password is required."}
    if len(fs) > 1:
        fn = _f(_P, "encrypt_pdf_bulk")
        return fn(fs, pw) if fn else _NA
    fn = _f(_P, "encrypt_pdf")
    return fn(fs[0], pw) if fn else _NA

def _r_dec(fs, p, _):
    pw = _g(p, "password", "").strip()
    if not pw:
        return {"status": "Failure", "message": "Password is required."}
    if len(fs) > 1:
        fn = _f(_P, "decrypt_pdf_bulk")
        return fn(fs, pw) if fn else _NA
    fn = _f(_P, "decrypt_pdf")
    return fn(fs[0], pw) if fn else _NA

def _r_w2p(fs, p, _):
    if len(fs) > 1:
        fn = _f(_P, "word_to_pdf_bulk")
        return fn(fs) if fn else _NA
    fn = _f(_P, "word_to_pdf")
    return fn(fs[0]) if fn else _NA

# GST
def _r_g1(fs, p, _):
    if len(fs) > 1:
        fn = _f(_GJ, "gstr1_to_excel_bulk")
        return fn(fs) if fn else _NA
    fn = _f(_GJ, "gstr1_to_excel")
    return fn(fs[0]) if fn else _NA

def _r_g2b(fs, p, _):
    if len(fs) > 1:
        fn = _f(_GJ, "gstr2b_to_excel_bulk")
        return fn(fs) if fn else _NA
    fn = _f(_GJ, "gstr2b_to_excel")
    return fn(fs[0]) if fn else _NA

def _r_g2am(fs, p, _):
    fn = _f(_G2A, "gstr2a_merge")
    return fn(fs) if fn else _NA

def _r_g2bm(fs, p, _):
    fn = _f(_G2B, "gstr2b_merge")
    return fn(fs) if fn else _NA

def _r_reco(fs, p, _):
    fn = _f(_RC, "reco_itr_2a")
    if not fn: return _NA
    if len(fs) < 2:
        return {"status": "Failure",
                "message": "File 1: Purchase Register (ITR) · File 2: Consolidated GSTR2A"}
    r = fn(fs[0], fs[1], tol_limit=int(_g(p, "tol_limit", "100") or 100))
    if r.get("status") == "Success":
        out = [x for x in [r.pop("working", None), r.pop("summary", None)] if x]
        r["output"] = out
    return r


# File Explorer
def _r_walk(fs, p, out_dir):
    fn = _f(_FE, "walk_folder")
    if not fn: return _NA
    root = p.get("root_folder", "").strip()
    if not root:
        return {"status": "Failure", "message": "Select a root folder first."}
    raw_exts  = p.get("extensions", "").strip()
    exts      = [e.strip() for e in raw_exts.split(",") if e.strip()] if raw_exts else None
    raw_depth = p.get("max_depth", "").strip()
    max_depth = int(raw_depth) if raw_depth.isdigit() else None
    dest = out_dir if out_dir else _default_out("Folder Walker")
    return fn(root, extensions=exts, max_depth=max_depth, out_dir=dest)

def _r_mkdirs(fs, p, out_dir):
    fn = _f(_FE, "create_folders_bulk")
    if not fn: return _NA
    root = p.get("root_folder", "").strip()
    if not root:
        return {"status": "Failure", "message": "Select a root folder first."}
    names = p.get("folder_names", "").strip()
    if not names:
        return {"status": "Failure", "message": "Enter folder names (one per line)."}
    return fn(root, names)

def _r_rename(fs, p, out_dir):
    fn = _f(_FE, "rename_files_bulk")
    if not fn: return _NA
    folder = p.get("folder", "").strip()
    if not folder:
        return {"status": "Failure", "message": "Select a folder first."}
    raw_num   = str(p.get("start_number", "0")).strip()
    start_num = int(raw_num) if raw_num.isdigit() else 0
    dest = out_dir if out_dir else _default_out("Bulk Rename")
    return fn(folder,
              prefix       = p.get("prefix", ""),
              suffix       = p.get("suffix", ""),
              find_text    = p.get("find_text", ""),
              replace_text = p.get("replace_text", ""),
              add_mod_date = bool(p.get("add_mod_date", False)),
              start_number = start_num,
              out_dir      = dest)

def _r_sort_files(fs, p, out_dir):
    fn = _f(_FE, "auto_sort_files")
    if not fn: return _NA
    src  = p.get("source_folder", "").strip()
    dst  = p.get("dest_folder",   "").strip()
    if not src: return {"status": "Failure", "message": "Select a source folder first."}
    if not dst: return {"status": "Failure", "message": "Select a destination folder first."}
    cats = p.get("categories", {})
    if not cats: return {"status": "Failure", "message": "At least one category is required."}
    dest = out_dir if out_dir else _default_out("Auto Sort")
    return fn(src, dst, categories=cats, action=p.get("action", "move"), out_dir=dest)

def _r_dupfind(fs, p, out_dir):
    fn = _f(_FE, "find_duplicates")
    if not fn: return _NA
    root = p.get("root_folder", "").strip()
    if not root: return {"status": "Failure", "message": "Select a root folder first."}
    dest = out_dir if out_dir else _default_out("Duplicate Finder")
    return fn(root, out_dir=dest)

# Other Formats
def _r_merge_docx(fs, p, out_dir):
    fn = _f(_DT, "merge_docx_files")
    if not fn: return _NA
    src = p.get("source_folder", "").strip()
    if not src: return {"status": "Failure", "message": "Select a folder with DOCX files."}
    # Map display label to backend sort_by key
    raw = p.get("sort_by", "Name (A → Z)")
    if   "Z" in raw and "→" in raw:  sort_by = "name_desc"
    elif "oldest" in raw.lower():         sort_by = "date"
    elif "newest" in raw.lower():         sort_by = "date_desc"
    else:                                 sort_by = "name"
    dest = out_dir if out_dir else _default_out("Merge DOCX")
    return fn(src, sort_by=sort_by, out_dir=dest)


# ── File Explorer widget classes (defined before catalogue so panel_class refs work) ──


class FolderPicker(ctk.CTkFrame):
    """Label + path entry + Browse button for selecting a single directory."""

    def __init__(self, parent, label: str, **kw):
        super().__init__(parent, fg_color="transparent", **kw)
        self._var = tk.StringVar()
        ctk.CTkLabel(self, text=label + ":", font=("Segoe UI", 12),
                     width=170, anchor="w").pack(side="left", padx=(0, 8))
        ctk.CTkEntry(self, textvariable=self._var, width=390,
                     placeholder_text="Click Browse to select a folder…"
                     ).pack(side="left", padx=(0, 8))
        ctk.CTkButton(self, text="Browse", width=82,
                      command=self._browse).pack(side="left")

    def _browse(self):
        d = filedialog.askdirectory()
        if d:
            self._var.set(d)

    def value(self) -> str:
        return self._var.get().strip()


class BulkTextArea(ctk.CTkFrame):
    """Label + scrollable CTkTextbox for multiline input (e.g. folder name list)."""

    _PH_COLOR = "gray45"

    def __init__(self, parent, label: str, placeholder: str = "", height: int = 150, **kw):
        super().__init__(parent, fg_color="transparent", **kw)
        self._ph       = placeholder
        self._ph_on    = bool(placeholder)
        ctk.CTkLabel(self, text=label + ":", font=("Segoe UI Semibold", 12)
                     ).pack(anchor="w", pady=(0, 4))
        self._tb = ctk.CTkTextbox(self, height=height, font=("Consolas", 11))
        self._tb.pack(fill="x")
        if placeholder:
            self._tb.insert("1.0", placeholder)
            self._tb.configure(text_color=self._PH_COLOR)
            self._tb.bind("<FocusIn>",  self._on_focus_in)
            self._tb.bind("<FocusOut>", self._on_focus_out)

    def _on_focus_in(self, _=None):
        if self._ph_on:
            self._tb.delete("1.0", "end")
            self._tb.configure(text_color="white")
            self._ph_on = False

    def _on_focus_out(self, _=None):
        if not self._tb.get("1.0", "end").strip():
            self._tb.insert("1.0", self._ph)
            self._tb.configure(text_color=self._PH_COLOR)
            self._ph_on = True

    def value(self) -> str:
        v = self._tb.get("1.0", "end").strip()
        return "" if (self._ph_on or v == self._ph.strip()) else v


class CategoriesEditorRow(ctk.CTkFrame):
    """One row: [category entry] [extensions entry] [delete button]."""

    def __init__(self, parent, cat_name: str, exts: list, on_delete, **kw):
        super().__init__(parent, fg_color="#1e2a38", corner_radius=4, **kw)
        self._cat_var = tk.StringVar(value=cat_name)
        self._ext_var = tk.StringVar(value=", ".join(exts))
        ctk.CTkEntry(self, textvariable=self._cat_var, width=138,
                     font=("Segoe UI", 11)).pack(side="left", padx=(6, 3), pady=4)
        ctk.CTkEntry(self, textvariable=self._ext_var, width=340,
                     font=("Segoe UI", 11),
                     placeholder_text=".pdf, .docx, .xlsx"
                     ).pack(side="left", padx=3, pady=4)
        ctk.CTkButton(self, text="✕", width=28, height=26,
                      fg_color="#7f1d1d", hover_color="#991b1b",
                      font=("Segoe UI", 11),
                      command=on_delete).pack(side="left", padx=(3, 6), pady=4)

    def get(self) -> tuple:
        cat  = self._cat_var.get().strip()
        raw  = self._ext_var.get().strip()
        exts = [e.strip() for e in raw.split(",") if e.strip()]
        return cat, exts


class CategoriesEditor(ctk.CTkFrame):
    """Scrollable list of category → extensions rows with Add / Reset buttons."""

    def __init__(self, parent, **kw):
        super().__init__(parent, fg_color="#141e2a", corner_radius=8, **kw)
        self._rows: list[CategoriesEditorRow] = []
        self._build()

    def _build(self):
        hdr = ctk.CTkFrame(self, fg_color="transparent")
        hdr.pack(fill="x", padx=10, pady=(8, 2))
        ctk.CTkLabel(hdr, text="File Categories",
                     font=("Segoe UI Semibold", 12)).pack(side="left")
        ctk.CTkButton(hdr, text="Reset to Defaults", width=124, height=26,
                      font=("Segoe UI", 10), fg_color="gray30", hover_color="gray20",
                      command=self._reset).pack(side="right", padx=4)
        ctk.CTkButton(hdr, text="+ Add Category", width=112, height=26,
                      font=("Segoe UI", 10),
                      command=lambda: self._add_row("New Category", [])
                      ).pack(side="right", padx=4)

        # Column header labels
        col = ctk.CTkFrame(self, fg_color="transparent")
        col.pack(fill="x", padx=10, pady=(0, 1))
        ctk.CTkLabel(col, text="Category Name", font=("Segoe UI", 10),
                     text_color="gray50", width=148, anchor="w").pack(side="left", padx=6)
        ctk.CTkLabel(col, text="Extensions (comma-separated)", font=("Segoe UI", 10),
                     text_color="gray50", anchor="w").pack(side="left", padx=3)

        self._scroll = ctk.CTkScrollableFrame(
            self, fg_color="#0d1520", height=230, corner_radius=6)
        self._scroll.pack(fill="x", padx=10, pady=(0, 8))

        self._reset()

    def _add_row(self, cat_name: str, exts: list):
        row = CategoriesEditorRow(
            self._scroll, cat_name, exts,
            on_delete=lambda r=None: self._delete_row(row))
        row.pack(fill="x", pady=2, padx=2)
        self._rows.append(row)

    def _delete_row(self, row):
        if row in self._rows:
            self._rows.remove(row)
        row.pack_forget()
        row.destroy()

    def _reset(self):
        for row in self._rows[:]:
            self._delete_row(row)
        for cat, exts in _DEFAULT_CATEGORIES.items():
            self._add_row(cat, exts)

    def get_categories(self) -> dict:
        result = {}
        for row in self._rows:
            cat, exts = row.get()
            if cat and exts:
                result[cat] = exts
        return result


class FileExplorerPanel(ctk.CTkScrollableFrame):
    """Panel for folder-based File Explorer tools (no file list — uses folder pickers)."""

    def __init__(self, parent, tool: dict, **kw):
        super().__init__(parent, fg_color="#111111", corner_radius=0, **kw)
        self._tool    = tool
        self._running = False
        self._widgets: dict[str, object] = {}
        self._build()

    def _build(self):
        t = self._tool

        # Title card
        card = ctk.CTkFrame(self, fg_color="#0d2137", corner_radius=10)
        card.pack(fill="x", padx=14, pady=(14, 6))
        ctk.CTkLabel(card, text=t["name"],
                     font=("Segoe UI Semibold", 15)).pack(anchor="w", padx=14, pady=(10, 2))
        ctk.CTkLabel(card, text=t["desc"], font=("Segoe UI", 11),
                     text_color="#8899aa", wraplength=780, justify="left"
                     ).pack(anchor="w", padx=14, pady=(0, 10))

        # Dynamic input widgets
        for inp in t.get("ui_inputs", []):
            self._build_input(inp)

        # Output folder (optional)
        if t.get("has_output_folder", True):
            of = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
            of.pack(fill="x", padx=14, pady=4)
            ctk.CTkLabel(of, text="Output Folder",
                         font=("Segoe UI Semibold", 12)).pack(anchor="w", padx=12, pady=(8, 4))
            outrow = ctk.CTkFrame(of, fg_color="transparent")
            outrow.pack(fill="x", padx=12, pady=(0, 10))
            self._out_var = tk.StringVar()
            ctk.CTkEntry(outrow, textvariable=self._out_var, width=480,
                         placeholder_text=(
                             "Leave blank → Desktop / EfficientToolKitOutput / ToolName / Timestamp"
                         )).pack(side="left", padx=(0, 8))
            ctk.CTkButton(outrow, text="Browse", width=82,
                          command=self._browse_out).pack(side="left")
        else:
            self._out_var = tk.StringVar()

        # Run row
        af = ctk.CTkFrame(self, fg_color="transparent")
        af.pack(fill="x", padx=14, pady=6)
        self._run_btn = ctk.CTkButton(
            af, text="▶   Run Tool", font=("Segoe UI Semibold", 13),
            width=140, height=38, fg_color="#1a6b3a", hover_color="#145530",
            command=self._run)
        self._run_btn.pack(side="left")
        self._prog = ctk.CTkProgressBar(af, width=340, mode="indeterminate")
        self._prog.pack(side="left", padx=14)
        self._prog.set(0)
        self._last_output_dir: str = ""
        self._open_out_btn = ctk.CTkButton(
            af, text="📂 Open Output", width=128, height=38,
            font=("Segoe UI", 11), fg_color="gray25", hover_color="gray20",
            state="disabled", command=self._open_output)
        self._open_out_btn.pack(side="left", padx=4)

        # Log area
        lf = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        lf.pack(fill="x", padx=14, pady=(4, 16))
        lhdr = ctk.CTkFrame(lf, fg_color="transparent")
        lhdr.pack(fill="x", padx=12, pady=(8, 2))
        ctk.CTkLabel(lhdr, text="Log", font=("Segoe UI Semibold", 12)).pack(side="left")
        ctk.CTkButton(lhdr, text="Clear Log", width=76, height=22,
                      font=("Segoe UI", 10), fg_color="gray25", hover_color="gray20",
                      command=self._clear_log).pack(side="right")
        self._log = ctk.CTkTextbox(lf, height=210, font=("Consolas", 10),
                                   state="disabled", fg_color="#141414")
        self._log.pack(fill="x", padx=12, pady=(0, 10))

    def _build_input(self, inp: dict):
        itype = inp["type"]
        key   = inp["key"]

        if itype == "folder":
            frame = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
            frame.pack(fill="x", padx=14, pady=4)
            fp = FolderPicker(frame, label=inp.get("label", key))
            fp.pack(fill="x", padx=12, pady=8)
            self._widgets[key] = fp

        elif itype == "textarea":
            frame = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
            frame.pack(fill="x", padx=14, pady=4)
            ctk.CTkFrame(frame, height=4, fg_color="transparent").pack()
            ta = BulkTextArea(frame,
                              label=inp.get("label", key),
                              placeholder=inp.get("ph", ""),
                              height=inp.get("height", 150))
            ta.pack(fill="x", padx=12, pady=(0, 8))
            self._widgets[key] = ta

        elif itype == "categories_editor":
            ce = CategoriesEditor(self)
            ce.pack(fill="x", padx=14, pady=4)
            self._widgets[key] = ce

        elif itype == "entry":
            frame = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
            frame.pack(fill="x", padx=14, pady=4)
            row = ctk.CTkFrame(frame, fg_color="transparent")
            row.pack(fill="x", padx=12, pady=8)
            ctk.CTkLabel(row, text=inp.get("label", key) + ":",
                         font=("Segoe UI", 12), width=220, anchor="w"
                         ).pack(side="left", padx=(0, 8))
            var = tk.StringVar(value=str(inp.get("default", "")))
            ctk.CTkEntry(row, textvariable=var, width=360,
                         placeholder_text=inp.get("ph", "")).pack(side="left")
            self._widgets[key] = var

        elif itype == "optionmenu":
            frame = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
            frame.pack(fill="x", padx=14, pady=4)
            row = ctk.CTkFrame(frame, fg_color="transparent")
            row.pack(fill="x", padx=12, pady=8)
            ctk.CTkLabel(row, text=inp.get("label", key) + ":",
                         font=("Segoe UI", 12), width=220, anchor="w"
                         ).pack(side="left", padx=(0, 8))
            opts = inp.get("options", [])
            var  = tk.StringVar(value=str(inp.get("default", opts[0] if opts else "")))
            ctk.CTkOptionMenu(row, variable=var, values=opts, width=200).pack(side="left")
            self._widgets[key] = var

        elif itype == "checkbox":
            frame = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
            frame.pack(fill="x", padx=14, pady=4)
            row = ctk.CTkFrame(frame, fg_color="transparent")
            row.pack(fill="x", padx=12, pady=8)
            ctk.CTkLabel(row, text=inp.get("label", key) + ":",
                         font=("Segoe UI", 12), width=320, anchor="w"
                         ).pack(side="left", padx=(0, 8))
            var = tk.BooleanVar(value=bool(inp.get("default", False)))
            ctk.CTkCheckBox(row, text="", variable=var).pack(side="left")
            self._widgets[key] = var

    def _collect_params(self) -> dict:
        params: dict = {}
        for key, widget in self._widgets.items():
            if isinstance(widget, FolderPicker):
                params[key] = widget.value()
            elif isinstance(widget, BulkTextArea):
                params[key] = widget.value()
            elif isinstance(widget, CategoriesEditor):
                params[key] = widget.get_categories()
            elif isinstance(widget, (tk.StringVar, tk.BooleanVar)):
                params[key] = widget.get()
        return params

    def _browse_out(self):
        d = filedialog.askdirectory(title="Select output folder")
        if d:
            self._out_var.set(d)

    def _clear_log(self):
        self._log.configure(state="normal")
        self._log.delete("1.0", "end")
        self._log.configure(state="disabled")

    def _log_write(self, msg: str):
        self._log.configure(state="normal")
        self._log.insert("end", msg + "\n")
        self._log.see("end")
        self._log.configure(state="disabled")

    def _run(self):
        if self._running:
            return
        params    = self._collect_params()
        out_dir   = self._out_var.get().strip()
        tool_name = self._tool["name"]
        runner    = self._tool["run"]

        self._running = True
        self._run_btn.configure(state="disabled", text="  Running…")
        self._prog.start()
        self._log_write(f"{'─' * 55}")
        self._log_write(f"▶  {tool_name}")
        self._log_write(f"   Started: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")

        def _task():
            try:
                result = runner([], params, out_dir)
            except Exception as exc:
                result = {"status": "Failure", "message": str(exc)}
            self.after(0, self._done, result)

        threading.Thread(target=_task, daemon=True).start()

    def _done(self, result: dict):
        self._running = False
        self._run_btn.configure(state="normal", text="▶   Run Tool")
        self._prog.stop()
        self._prog.set(0)

        status  = result.get("status", "?")
        msg     = result.get("message", "")
        out     = result.get("output")
        odir    = result.get("output_dir", "")
        details = result.get("details", "")

        if status == "Success":
            self._log_write(f"✓  Success — {msg}")
            if odir:
                self._log_write(f"   Output folder: {odir}")
                if os.path.isdir(odir):
                    self._last_output_dir = odir
                    self._open_out_btn.configure(state="normal")
            if isinstance(out, list):
                for f in out:
                    self._log_write(f"   → {os.path.basename(str(f))}")
            elif out:
                self._log_write(f"   → {os.path.basename(str(out))}")
        else:
            self._log_write(f"✗  Failed — {msg}")

        if details:
            for line in details.splitlines()[:30]:
                self._log_write(f"   {line}")
            extra = len(details.splitlines()) - 30
            if extra > 0:
                self._log_write(f"   … and {extra} more lines (see output folder)")

    def _open_output(self):
        if self._last_output_dir and os.path.isdir(self._last_output_dir):
            os.startfile(self._last_output_dir)


# ── Tool catalogue ────────────────────────────────────────────────────────────
# Each dict: name, desc, ft (file_types), multi, params (list), run (callable)
# Param dict keys: key, label, type (entry|optionmenu|checkbox), options, default, ph (placeholder)

T_FILE_EXPLORER = [
    {
        "name": "Folder Walker",
        "desc": ("Walk a folder tree and export a full file inventory to Excel.\n"
                 "Columns: File Name, Folder, Full Path, Extension, Size (KB), Date Modified."),
        "panel_class": FileExplorerPanel,
        "has_output_folder": True,
        "ui_inputs": [
            {"type": "folder", "key": "root_folder", "label": "Root Folder"},
            {"type": "entry",  "key": "extensions",
             "label": "Extension Filter (optional)",
             "ph": ".pdf, .xlsx, .docx   (blank = all files)", "default": ""},
            {"type": "entry",  "key": "max_depth",
             "label": "Max Depth (optional)",
             "ph": "Blank = unlimited   |   1 = top-level only   |   2 = one level down",
             "default": ""},
        ],
        "run": _r_walk,
    },
    {
        "name": "Bulk Create Folders",
        "desc": ("Paste folder names (one per line) and create them all inside a root folder.\n"
                 "Supports nested paths:  Client A/ITR/2024-25"),
        "panel_class": FileExplorerPanel,
        "has_output_folder": False,
        "ui_inputs": [
            {"type": "folder",   "key": "root_folder",   "label": "Create Folders Inside"},
            {"type": "textarea", "key": "folder_names",  "label": "Folder Names",
             "ph": "Client A\nClient B\nClient C/ITR/2024-25\nClient C/GST/2024-25",
             "height": 200},
        ],
        "run": _r_mkdirs,
    },
    {
        "name": "Bulk Rename Files",
        "desc": ("Rename all files in a folder.\n"
                 "Options: add prefix / suffix, find-and-replace text in filename,\n"
                 "prepend modification date (YYYYMMDD_), or add sequential numbering.\n"
                 "A rename report (Excel) is saved to the output folder."),
        "panel_class": FileExplorerPanel,
        "has_output_folder": True,
        "ui_inputs": [
            {"type": "folder",   "key": "folder",       "label": "Folder to Rename In"},
            {"type": "entry",    "key": "prefix",       "label": "Add Prefix",
             "ph": "e.g.  HDFC_   (blank = none)", "default": ""},
            {"type": "entry",    "key": "suffix",       "label": "Add Suffix",
             "ph": "e.g.  _2024-25   (blank = none)", "default": ""},
            {"type": "entry",    "key": "find_text",    "label": "Find Text in Filename",
             "ph": "Text to find in filename   (blank = skip)", "default": ""},
            {"type": "entry",    "key": "replace_text", "label": "Replace With",
             "ph": "Replacement text   (blank = delete found text)", "default": ""},
            {"type": "checkbox", "key": "add_mod_date",
             "label": "Prepend Modification Date  (YYYYMMDD_filename)", "default": False},
            {"type": "entry",    "key": "start_number", "label": "Sequential Numbering Start",
             "ph": "0 = disabled   |   1 = start from 0001_   |   100 = start from 0100_",
             "default": "0"},
        ],
        "run": _r_rename,
    },
    {
        "name": "Auto Sort Files",
        "desc": ("Move or copy files from a source folder into categorized subfolders\n"
                 "based on file extension.  Files with no matching category go to _Uncategorized.\n"
                 "Customize, add, or delete categories below.  A sort report (Excel) is saved."),
        "panel_class": FileExplorerPanel,
        "has_output_folder": True,
        "ui_inputs": [
            {"type": "folder",           "key": "source_folder", "label": "Source Folder"},
            {"type": "folder",           "key": "dest_folder",   "label": "Destination Folder"},
            {"type": "optionmenu",       "key": "action",        "label": "Action",
             "options": ["move", "copy"], "default": "move"},
            {"type": "categories_editor","key": "categories"},
        ],
        "run": _r_sort_files,
    },
    {
        "name": "Duplicate File Finder",
        "desc": ("Recursively scan a folder and produce an Excel report with two sheets:\n"
                 "• Sheet 1 — Exact Duplicates: files with identical content (same MD5 hash)\n"
                 "• Sheet 2 — Name Clashes: files with the same filename but different content"),
        "panel_class": FileExplorerPanel,
        "has_output_folder": True,
        "ui_inputs": [
            {"type": "folder", "key": "root_folder", "label": "Folder to Scan"},
        ],
        "run": _r_dupfind,
    },
]

T_EXCEL = [
    {"name": "Combine CSV",
     "desc": "Merge multiple CSV files into one using automatic encoding detection.",
     "ft": [("CSV Files", "*.csv")], "multi": True, "params": [], "run": _r_ccsv},

    {"name": "Combine CSV (Simple)",
     "desc": "Simple CSV merge without encoding detection (faster, less safe).",
     "ft": [("CSV Files", "*.csv")], "multi": True, "params": [], "run": _r_ccsv_old},

    {"name": "CSV → XLSX",
     "desc": "Convert one or more CSV files to Excel XLSX format.",
     "ft": [("CSV Files", "*.csv")], "multi": True, "params": [], "run": _r_c2x},

    {"name": "XLSX → CSV",
     "desc": "Convert one or more Excel files to CSV format.",
     "ft": [("Excel Files", "*.xlsx *.xls")], "multi": True, "params": [], "run": _r_x2c},

    {"name": "Combine Excel",
     "desc": ("Combine Excel files or sheets into one.\n"
              "Mode 'file' → stack all files (select multiple files).\n"
              "Mode 'sheets' → combine all sheets within one file (select 1 file)."),
     "ft": [("Excel Files", "*.xlsx *.xls")], "multi": True,
     "params": [
         {"key": "mode",  "label": "Mode",        "type": "optionmenu",
          "options": ["file", "sheets"], "default": "file"},
         {"key": "sheet", "label": "Sheet Index", "type": "entry",
          "default": "0", "ph": "0 = first sheet"},
     ], "run": _r_cxl},

    {"name": "Combine Sheets (Bulk)",
     "desc": "For each Excel file, combine all its sheets into one sheet individually.",
     "ft": [("Excel Files", "*.xlsx")], "multi": True,
     "params": [
         {"key": "sheet", "label": "Sheet Index", "type": "entry",
          "default": "0", "ph": "0 = first sheet"},
     ], "run": _r_cxlb},

    {"name": "Split Excel by Column",
     "desc": "Split rows into separate files or sheets based on unique values in a column.",
     "ft": [("Excel Files", "*.xlsx")], "multi": False,
     "params": [
         {"key": "cols",  "label": "Column Name",  "type": "entry",
          "default": "", "ph": "Exact column name (case-sensitive)"},
         {"key": "sheet", "label": "Sheet Index",  "type": "entry",
          "default": "0", "ph": "0 = first sheet"},
         {"key": "mode",  "label": "Output Mode",  "type": "optionmenu",
          "options": ["file", "sheets"], "default": "file"},
     ], "run": _r_sxl},

    {"name": "XLS → XLSX",
     "desc": "Convert legacy .xls files to modern .xlsx format (preserves all sheets).",
     "ft": [("XLS Files", "*.xls")], "multi": True, "params": [], "run": _r_xls},

    {"name": "Mail Merge",
     "desc": ("Merge Excel data rows into a Word template.\n"
              "Add Excel file (.xlsx) first, then the Word template (.docx)."),
     "ft": [("Excel & Word", "*.xlsx *.docx")], "multi": True, "params": [], "run": _r_mm},

    {"name": "Combine Text Files",
     "desc": "Concatenate multiple text files into a single output file (checks for emojis).",
     "ft": [("Text Files", "*.txt"), ("All Files", "*.*")], "multi": True,
     "params": [], "run": _r_txt},
]

T_PDF = [
    {"name": "Split PDF",
     "desc": ("Split a single PDF by mode:\n"
              "• page_wise — one file per page\n"
              "• cummulative — grows page by page\n"
              "• oddeven — separate odd/even pages\n"
              "• ranges — fixed-size sets\n"
              "• split_equal — N equal parts"),
     "ft": [("PDF Files", "*.pdf")], "multi": False,
     "params": [
         {"key": "split_type", "label": "Split Mode", "type": "optionmenu",
          "options": ["page_wise", "cummulative", "oddeven", "ranges", "split_equal"],
          "default": "page_wise"},
         {"key": "split_set",  "label": "Set Size / N Parts", "type": "entry",
          "default": "1", "ph": "Pages per set, or number of equal parts"},
     ], "run": _r_spdf},

    {"name": "Split PDF (Custom Range)",
     "desc": "Extract specific page ranges from one or more PDFs.\nFormat: 1-3,5-7,10-12",
     "ft": [("PDF Files", "*.pdf")], "multi": True,
     "params": [
         {"key": "ranges_input", "label": "Page Ranges", "type": "entry",
          "default": "", "ph": "e.g. 1-3,5-7"},
     ], "run": _r_spdf_rng},

    {"name": "Split PDF (by N Files)",
     "desc": "Split each PDF into a fixed number of output files.",
     "ft": [("PDF Files", "*.pdf")], "multi": True,
     "params": [
         {"key": "num_pdfs", "label": "Number of Output PDFs", "type": "entry",
          "default": "2", "ph": "e.g. 3"},
     ], "run": _r_spdf_n},

    {"name": "Split PDF (by Pages)",
     "desc": "Split so each output file contains a fixed number of pages.",
     "ft": [("PDF Files", "*.pdf")], "multi": True,
     "params": [
         {"key": "pages_per_pdf", "label": "Pages per File", "type": "entry",
          "default": "10", "ph": "e.g. 10"},
     ], "run": _r_spdf_pg},

    {"name": "Combine PDF",
     "desc": "Merge multiple PDFs into one. Optionally add blank pages for duplex printing.",
     "ft": [("PDF Files", "*.pdf")], "multi": True,
     "params": [
         {"key": "odd_even", "label": "Add Blank Page for Odd-Page Files (Duplex)",
          "type": "checkbox", "default": False},
     ], "run": _r_cpdf},

    {"name": "Sort PDF (Reverse)",
     "desc": "Reverse the page order of one or more PDF files.",
     "ft": [("PDF Files", "*.pdf")], "multi": True, "params": [], "run": _r_sort},

    {"name": "Encrypt PDF",
     "desc": "Password-protect one or more PDF files.",
     "ft": [("PDF Files", "*.pdf")], "multi": True,
     "params": [
         {"key": "password", "label": "Password", "type": "entry",
          "default": "", "ph": "Enter encryption password"},
     ], "run": _r_enc},

    {"name": "Decrypt PDF",
     "desc": "Remove password protection from one or more PDF files.",
     "ft": [("PDF Files", "*.pdf")], "multi": True,
     "params": [
         {"key": "password", "label": "Password", "type": "entry",
          "default": "", "ph": "Enter existing password to unlock"},
     ], "run": _r_dec},

    {"name": "Word → PDF",
     "desc": "Convert .docx / .doc file(s) to PDF using LibreOffice.\n"
             "LibreOffice must be installed at C:\\Program Files\\LibreOffice.",
     "ft": [("Word Files", "*.docx *.doc")], "multi": True, "params": [], "run": _r_w2p},
]

T_GST = [
    {"name": "GSTR1 JSON → Excel",
     "desc": ("Convert GSTR1 JSON file(s) to Excel.\n"
              "Creates individual sheets per table (B2B, B2CL, CDNR, EXPORT, …)\n"
              "plus a consolidated 'effcorp_all_combined' sheet."),
     "ft": [("JSON Files", "*.json")], "multi": True, "params": [], "run": _r_g1},

    {"name": "GSTR2B JSON → Excel",
     "desc": ("Convert GSTR2B JSON file(s) to Excel.\n"
              "Creates sheets for B2B, B2BA, CDNR, CDNRA, ISD, IMPG\n"
              "plus a consolidated sheet."),
     "ft": [("JSON Files", "*.json")], "multi": True, "params": [], "run": _r_g2b},

    {"name": "Combine GSTR2A Excel",
     "desc": ("Combine multiple GSTR2A Excel exports (downloaded from GST portal).\n"
              "Processes sheets: B2B, B2BA, CDNR, CDNRA.\n"
              "Outputs a single consolidated file ready for reconciliation."),
     "ft": [("Excel Files", "*.xlsx")], "multi": True, "params": [], "run": _r_g2am},

    {"name": "Combine GSTR2B Excel",
     "desc": ("Combine multiple GSTR2B Excel exports (downloaded from GST portal).\n"
              "Processes sheets: B2B, B2BA, CDNR, CDNRA, ISD, IMPG.\n"
              "Outputs a single consolidated file."),
     "ft": [("Excel Files", "*.xlsx")], "multi": True, "params": [], "run": _r_g2bm},
]

T_RECO = [
    {"name": "GSTR2A vs Purchase Register",
     "desc": ("End-to-end reconciliation of GSTR2A against ITR/Purchase Register.\n\n"
              "File 1 (add first): ITR / Purchase Register (.xlsx)\n"
              "File 2 (add second): Consolidated GSTR2A (.xlsx)\n\n"
              "Matching stages: GSTIN 3-Way → GSTIN 2-Way → PAN 3-Way → PAN 2-Way → Fuzzy.\n"
              "Outputs: Working.xlsx + Summary.xlsx"),
     "ft": [("Excel Files", "*.xlsx")], "multi": True,
     "params": [
         {"key": "tol_limit", "label": "Tolerance Limit (₹)", "type": "entry",
          "default": "100", "ph": "Rupee tolerance for amount matching (e.g. 100)"},
     ], "run": _r_reco},
]

T_OTHER_FORMATS = [
    {
        "name": "Merge DOCX Files",
        "desc": ("Merge all .docx files in a folder into one single Word document.\n"
                 "Files are joined in the selected sort order with a page break between each.\n\n"
                 "Best suited for text / table documents.\n"
                 "Note: embedded images may not transfer — check the merged file after running."),
        "panel_class": FileExplorerPanel,
        "has_output_folder": True,
        "ui_inputs": [
            {"type": "folder",     "key": "source_folder", "label": "Folder with DOCX Files"},
            {"type": "optionmenu", "key": "sort_by",        "label": "Merge Order",
             "options": ["Name (A → Z)", "Name (Z → A)",
                         "Date Modified (oldest first)", "Date Modified (newest first)"],
             "default": "Name (A → Z)"},
        ],
        "run": _r_merge_docx,
    },
]

CATALOGUE: dict[str, list] = {
    "File Explorer":  T_FILE_EXPLORER,
    "Excel & CSV":    T_EXCEL,
    "PDF Tools":      T_PDF,
    "GST Tools":      T_GST,
    "Reconciliation": T_RECO,
    "Other Formats":  T_OTHER_FORMATS,
}


# ── UI Components ─────────────────────────────────────────────────────────────

class FileList(ctk.CTkFrame):
    """Scrollable file list with add / reorder / remove controls."""

    def __init__(self, parent, file_types: list, **kw):
        super().__init__(parent, **kw)
        self._ft    = file_types + [("All Files", "*.*")]
        self._files: list[str] = []
        self._build()

    def _build(self):
        # header row
        hdr = ctk.CTkFrame(self, fg_color="transparent")
        hdr.pack(fill="x", padx=10, pady=(10, 3))
        ctk.CTkLabel(hdr, text="Input Files",
                     font=("Segoe UI Semibold", 12)).pack(side="left")
        self._cnt = ctk.CTkLabel(hdr, text="0 files",
                                 text_color="gray60", font=("Segoe UI", 11))
        self._cnt.pack(side="right")

        # button row
        btns = ctk.CTkFrame(self, fg_color="transparent")
        btns.pack(fill="x", padx=10, pady=(0, 4))

        def _b(txt, cmd, w=96, **kw2):
            ctk.CTkButton(btns, text=txt, width=w, height=26,
                          font=("Segoe UI", 10), command=cmd, **kw2).pack(side="left", padx=2)

        _b("+ Add File(s)", self._add)
        _b("+ Add Folder",  self._add_dir)
        ctk.CTkButton(btns, text="↑", width=28, height=26,
                      command=self._up).pack(side="left", padx=2)
        ctk.CTkButton(btns, text="↓", width=28, height=26,
                      command=self._dn).pack(side="left", padx=2)
        _b("✕ Remove", self._rm, fg_color="#c0392b", hover_color="#922b21")
        _b("Clear All",  self._clr, w=78, fg_color="gray30", hover_color="gray20")

        # list box + scrollbar
        lf = ctk.CTkFrame(self, fg_color="#1a1a1a", corner_radius=6)
        lf.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        self._lb = tk.Listbox(
            lf, selectmode=tk.EXTENDED,
            bg="#1a1a1a", fg="#d0d0d0",
            selectbackground="#1a4f7a", selectforeground="white",
            relief="flat", bd=0, highlightthickness=0,
            font=("Segoe UI", 10), activestyle="none")
        self._sb = tk.Scrollbar(lf, orient="vertical", command=self._lb.yview,
                                bg="#2a2a2a", troughcolor="#1a1a1a")
        self._lb.configure(yscrollcommand=self._sb.set)
        self._sb.pack(side="right", fill="y")
        self._lb.pack(side="left", fill="both", expand=True, padx=(4, 0), pady=4)
        self._refresh()

    def _refresh(self):
        self._lb.delete(0, "end")
        if not self._files:
            self._lb.insert("end", "  Use the buttons above to add files…")
            self._lb.itemconfig(0, fg="#444")
        else:
            for i, f in enumerate(self._files):
                self._lb.insert("end", f"  [{i+1}]  {os.path.basename(f)}")
        n = len(self._files)
        self._cnt.configure(text=f"{n} file{'s' if n != 1 else ''}")

    def _add(self):
        fls = filedialog.askopenfilenames(filetypes=self._ft)
        for f in fls:
            if f not in self._files:
                self._files.append(f)
        self._refresh()

    def _add_dir(self):
        d = filedialog.askdirectory(title="Select folder")
        if not d: return
        exts: set[str] = set()
        for _, pat in self._ft:
            for e in pat.split():
                exts.add(e.replace("*", "").lower())
        for fn in sorted(os.listdir(d)):
            fp = os.path.join(d, fn)
            _, ext = os.path.splitext(fn)
            if os.path.isfile(fp) and (not exts or ext.lower() in exts or "." in exts):
                if fp not in self._files:
                    self._files.append(fp)
        self._refresh()

    def _up(self):
        if not self._files: return
        sel = list(self._lb.curselection())
        if not sel or sel[0] == 0: return
        for i in sel:
            self._files[i - 1], self._files[i] = self._files[i], self._files[i - 1]
        self._refresh()
        for i in sel: self._lb.selection_set(i - 1)

    def _dn(self):
        if not self._files: return
        sel = list(self._lb.curselection())
        if not sel or sel[-1] >= len(self._files) - 1: return
        for i in reversed(sel):
            self._files[i], self._files[i + 1] = self._files[i + 1], self._files[i]
        self._refresh()
        for i in sel: self._lb.selection_set(i + 1)

    def _rm(self):
        if not self._files: return
        for i in sorted(self._lb.curselection(), reverse=True):
            if i < len(self._files): self._files.pop(i)
        self._refresh()

    def _clr(self):
        self._files.clear()
        self._refresh()

    @property
    def files(self) -> list[str]:
        return list(self._files)


class ParamRow(ctk.CTkFrame):
    """A single parameter row: label + input widget."""

    def __init__(self, parent, cfg: dict, **kw):
        super().__init__(parent, fg_color="transparent", **kw)
        self._cfg = cfg
        t = cfg.get("type", "entry")

        ctk.CTkLabel(self, text=cfg["label"] + ":", font=("Segoe UI", 12),
                     width=190, anchor="w").pack(side="left", padx=(0, 8))

        if t == "entry":
            self._var = tk.StringVar(value=str(cfg.get("default", "")))
            ctk.CTkEntry(self, textvariable=self._var, width=320,
                         placeholder_text=cfg.get("ph", "")).pack(side="left")
        elif t == "optionmenu":
            self._var = tk.StringVar(value=str(cfg.get("default", cfg["options"][0])))
            ctk.CTkOptionMenu(self, variable=self._var,
                              values=cfg["options"], width=220).pack(side="left")
        elif t == "checkbox":
            self._var = tk.BooleanVar(value=bool(cfg.get("default", False)))
            ctk.CTkCheckBox(self, text="", variable=self._var).pack(side="left")

    def value(self):
        v = self._var.get()
        return bool(v) if self._cfg.get("type") == "checkbox" else v


class ToolPanel(ctk.CTkScrollableFrame):
    """Complete tool UI: file list + parameters + output folder + run + log."""

    def __init__(self, parent, tool: dict, **kw):
        super().__init__(parent, fg_color="#111111", corner_radius=0, **kw)
        self._tool        = tool
        self._running     = False
        self._param_rows: list[ParamRow] = []
        self._build()

    # ── layout ────────────────────────────────────────────────────────────────
    def _build(self):
        t = self._tool

        # ─ title card ─────────────────────────────────────────────────────────
        card = ctk.CTkFrame(self, fg_color="#0d2137", corner_radius=10)
        card.pack(fill="x", padx=14, pady=(14, 6))
        ctk.CTkLabel(card, text=t["name"],
                     font=("Segoe UI Semibold", 15)).pack(anchor="w", padx=14, pady=(10, 2))
        ctk.CTkLabel(card, text=t["desc"], font=("Segoe UI", 11),
                     text_color="#8899aa", wraplength=780, justify="left"
                     ).pack(anchor="w", padx=14, pady=(0, 10))

        # ─ file list ──────────────────────────────────────────────────────────
        self._fl = FileList(self, file_types=t["ft"],
                            fg_color="#1c1c1c", corner_radius=8, height=190)
        self._fl.pack(fill="x", padx=14, pady=4)

        # ─ parameters ─────────────────────────────────────────────────────────
        if t["params"]:
            pf = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
            pf.pack(fill="x", padx=14, pady=4)
            ctk.CTkLabel(pf, text="Parameters",
                         font=("Segoe UI Semibold", 12)).pack(anchor="w", padx=12, pady=(8, 4))
            for cfg in t["params"]:
                row = ParamRow(pf, cfg)
                row.pack(fill="x", padx=12, pady=4)
                self._param_rows.append(row)
            ctk.CTkFrame(pf, height=6, fg_color="transparent").pack()

        # ─ output folder ──────────────────────────────────────────────────────
        of = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        of.pack(fill="x", padx=14, pady=4)
        ctk.CTkLabel(of, text="Output Folder",
                     font=("Segoe UI Semibold", 12)).pack(anchor="w", padx=12, pady=(8, 4))
        outrow = ctk.CTkFrame(of, fg_color="transparent")
        outrow.pack(fill="x", padx=12, pady=(0, 10))
        self._out_var = tk.StringVar()
        ctk.CTkEntry(outrow, textvariable=self._out_var, width=480,
                     placeholder_text=(
                         "Leave blank → Desktop / EfficientToolKitOutput / ToolName / Timestamp"
                     )).pack(side="left", padx=(0, 8))
        ctk.CTkButton(outrow, text="Browse", width=82,
                      command=self._browse_out).pack(side="left")

        # ─ action row ─────────────────────────────────────────────────────────
        af = ctk.CTkFrame(self, fg_color="transparent")
        af.pack(fill="x", padx=14, pady=6)
        self._run_btn = ctk.CTkButton(
            af, text="▶   Run Tool", font=("Segoe UI Semibold", 13),
            width=140, height=38,
            fg_color="#1a6b3a", hover_color="#145530",
            command=self._run)
        self._run_btn.pack(side="left")
        self._prog = ctk.CTkProgressBar(af, width=340, mode="indeterminate")
        self._prog.pack(side="left", padx=14)
        self._prog.set(0)
        self._last_output_dir: str = ""
        self._open_out_btn = ctk.CTkButton(
            af, text="📂 Open Output", width=128, height=38,
            font=("Segoe UI", 11), fg_color="gray25", hover_color="gray20",
            state="disabled", command=self._open_output)
        self._open_out_btn.pack(side="left", padx=4)

        # ─ log area ───────────────────────────────────────────────────────────
        lf = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        lf.pack(fill="x", padx=14, pady=(4, 16))
        lhdr = ctk.CTkFrame(lf, fg_color="transparent")
        lhdr.pack(fill="x", padx=12, pady=(8, 2))
        ctk.CTkLabel(lhdr, text="Log", font=("Segoe UI Semibold", 12)).pack(side="left")
        ctk.CTkButton(lhdr, text="Clear Log", width=76, height=22,
                      font=("Segoe UI", 10), fg_color="gray25", hover_color="gray20",
                      command=self._clear_log).pack(side="right")
        self._log = ctk.CTkTextbox(lf, height=210, font=("Consolas", 10),
                                   state="disabled", fg_color="#141414")
        self._log.pack(fill="x", padx=12, pady=(0, 10))

    # ── helpers ───────────────────────────────────────────────────────────────
    def _browse_out(self):
        d = filedialog.askdirectory(title="Select output folder")
        if d: self._out_var.set(d)

    def _clear_log(self):
        self._log.configure(state="normal")
        self._log.delete("1.0", "end")
        self._log.configure(state="disabled")

    def _log_write(self, msg: str):
        self._log.configure(state="normal")
        self._log.insert("end", msg + "\n")
        self._log.see("end")
        self._log.configure(state="disabled")

    # ── run logic ─────────────────────────────────────────────────────────────
    def _run(self):
        if self._running: return
        files = self._fl.files
        if not files:
            self._log_write("⚠  No files selected. Use 'Add File(s)' above.")
            return
        params    = {r._cfg["key"]: r.value() for r in self._param_rows}
        out_dir   = self._out_var.get()
        tool_name = self._tool["name"]
        runner    = self._tool["run"]

        self._running = True
        self._run_btn.configure(state="disabled", text="  Running…")
        self._prog.start()
        self._log_write(f"{'─' * 55}")
        self._log_write(f"▶  {tool_name}")
        ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self._log_write(f"   Started: {ts}  |  Files: {len(files)}")
        for i, f in enumerate(files):
            self._log_write(f"   [{i+1}] {os.path.basename(f)}")
        if params:
            self._log_write(f"   Params: {params}")

        def _task():
            try:
                result = runner(files, params, out_dir)
                result = _relocate(result, out_dir, tool_name)
            except Exception as e:
                result = {"status": "Failure", "message": str(e)}
            self.after(0, self._done, result)

        threading.Thread(target=_task, daemon=True).start()

    def _done(self, result: dict):
        self._running = False
        self._run_btn.configure(state="normal", text="▶   Run Tool")
        self._prog.stop()
        self._prog.set(0)

        status  = result.get("status", "?")
        msg     = result.get("message", "")
        out     = result.get("output")
        odir    = result.get("output_dir", "")
        mapping = result.get("mapping", {})

        if status == "Success":
            self._log_write(f"✓  Success — {msg}")
            if odir:
                self._log_write(f"   Output folder: {odir}")
                if os.path.isdir(odir):
                    self._last_output_dir = odir
                    self._open_out_btn.configure(state="normal")
            if isinstance(out, list):
                for f in out:
                    self._log_write(f"   → {os.path.basename(str(f))}")
            elif out:
                self._log_write(f"   → {os.path.basename(str(out))}")
        else:
            self._log_write(f"✗  Failed — {msg}")

        if mapping and isinstance(mapping, dict):
            ok  = sum(1 for v in mapping.values() if isinstance(v, dict) and v.get("status") == "Success")
            tot = len(mapping)
            self._log_write(f"   Per-file: {ok}/{tot} succeeded")
            for k, v in mapping.items():
                s = v.get("status", "?") if isinstance(v, dict) else str(v)
                nm = os.path.basename(str(k))
                self._log_write(f"     [{s:7s}]  {nm}")

    def _open_output(self):
        if self._last_output_dir and os.path.isdir(self._last_output_dir):
            os.startfile(self._last_output_dir)


# ── About dialog ──────────────────────────────────────────────────────────────

# ═════════════════════════════════════════════════════════════════════════════
# Special-tab dialogs & panels
# ═════════════════════════════════════════════════════════════════════════════

# ── Shared helper ─────────────────────────────────────────────────────────────

def _info_card(parent, title: str, body: str) -> ctk.CTkFrame:
    """A styled card with a bold title and multi-line body text."""
    card = ctk.CTkFrame(parent, fg_color="#0d2137", corner_radius=10)
    card.pack(fill="x", padx=14, pady=(10, 4))
    ctk.CTkLabel(card, text=title, font=("Segoe UI Semibold", 14),
                 text_color="#4fc3f7").pack(anchor="w", padx=14, pady=(10, 4))
    ctk.CTkLabel(card, text=body, font=("Segoe UI", 11),
                 text_color="#99b4cc", wraplength=680, justify="left"
                 ).pack(anchor="w", padx=14, pady=(0, 10))
    return card


# ── Login Dialog ──────────────────────────────────────────────────────────────

class LoginDialog(ctk.CTkToplevel):
    """Modal dialog for re-authentication after logout."""

    def __init__(self, parent, on_success):
        super().__init__(parent)
        self.title("Log In — EfficientToolKit")
        self.geometry("420x320")
        self.resizable(False, False)
        self.grab_set()
        self._on_success = on_success
        self._build()

    def _build(self):
        ctk.CTkLabel(self, text="Log In to Your Account",
                     font=("Segoe UI Semibold", 16)).pack(pady=(24, 4))
        ctk.CTkLabel(self, text="Enter the email and password you registered with.",
                     font=("Segoe UI", 11), text_color="gray55").pack(pady=(0, 16))

        form = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        form.pack(fill="x", padx=30, pady=4)

        for label, attr, show in [("Email ID", "_email", ""), ("Password", "_pwd", "*")]:
            row = ctk.CTkFrame(form, fg_color="transparent")
            row.pack(fill="x", padx=12, pady=6)
            ctk.CTkLabel(row, text=label + ":", width=100, anchor="w",
                         font=("Segoe UI", 12)).pack(side="left")
            var = tk.StringVar()
            ctk.CTkEntry(row, textvariable=var, width=220, show=show).pack(side="left")
            setattr(self, attr, var)

        self._msg = ctk.CTkLabel(self, text="", font=("Segoe UI", 11),
                                 text_color="#e74c3c")
        self._msg.pack(pady=4)

        btn_row = ctk.CTkFrame(self, fg_color="transparent")
        btn_row.pack(pady=8)
        ctk.CTkButton(btn_row, text="Log In", width=110,
                      fg_color="#1a6b3a", hover_color="#145530",
                      command=self._login).pack(side="left", padx=8)
        ctk.CTkButton(btn_row, text="Cancel", width=90,
                      fg_color="gray30", hover_color="gray20",
                      command=self.destroy).pack(side="left", padx=8)

    def _login(self):
        lic = load_license()
        if lic is None:
            self._msg.configure(text="No account found. Please register first.")
            return
        if self._email.get().strip().lower() != lic.get("email", ""):
            self._msg.configure(text="Email does not match registered account.")
            return
        if not verify_password(self._pwd.get(), lic.get("password_hash", "")):
            self._msg.configure(text="Incorrect password.")
            return
        cfg = load_config()
        cfg["logged_in"] = True
        save_config(cfg)
        self.destroy()
        self._on_success()


# ── Withdraw Consent Dialog ───────────────────────────────────────────────────

class WithdrawConsentDialog(ctk.CTkToplevel):
    """Requires the user to type 'I withdraw consent' before wiping data."""

    def __init__(self, parent, on_confirmed):
        super().__init__(parent)
        self.title("Withdraw Consent — Confirm")
        self.geometry("480x360")
        self.resizable(False, False)
        self.grab_set()
        self._on_confirmed = on_confirmed
        self._build()

    def _build(self):
        ctk.CTkLabel(self, text="Withdraw Consent & Delete All Data",
                     font=("Segoe UI Semibold", 15),
                     text_color="#e74c3c").pack(pady=(22, 6))

        warn = ("This action is irreversible.\n\n"
                "All your personal data stored on this device — including your email,\n"
                "mobile number, password, and license information — will be permanently\n"
                "deleted. The app will return to its initial state.\n\n"
                "To confirm, type exactly:  I withdraw consent")
        ctk.CTkLabel(self, text=warn, font=("Segoe UI", 11),
                     text_color="#c0a060", justify="center").pack(padx=24, pady=(0, 12))

        self._var = tk.StringVar()
        ctk.CTkEntry(self, textvariable=self._var, width=300,
                     placeholder_text="Type: I withdraw consent"
                     ).pack(pady=4)

        self._msg = ctk.CTkLabel(self, text="", font=("Segoe UI", 11),
                                 text_color="#e74c3c")
        self._msg.pack(pady=2)

        btn_row = ctk.CTkFrame(self, fg_color="transparent")
        btn_row.pack(pady=12)
        ctk.CTkButton(btn_row, text="Confirm & Delete",
                      fg_color="#7f1d1d", hover_color="#991b1b", width=150,
                      command=self._confirm).pack(side="left", padx=8)
        ctk.CTkButton(btn_row, text="Cancel", width=90,
                      fg_color="gray30", hover_color="gray20",
                      command=self.destroy).pack(side="left", padx=8)

    def _confirm(self):
        if self._var.get().strip() != "I withdraw consent":
            self._msg.configure(text="Text does not match. Please type exactly as shown.")
            return
        self.destroy()
        self._on_confirmed()


# ── Reset Password Dialog ─────────────────────────────────────────────────────

class ResetPasswordDialog(ctk.CTkToplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("Reset Password")
        self.geometry("420x320")
        self.resizable(False, False)
        self.grab_set()
        self._build()

    def _build(self):
        ctk.CTkLabel(self, text="Reset Password",
                     font=("Segoe UI Semibold", 16)).pack(pady=(22, 8))

        form = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        form.pack(fill="x", padx=30, pady=4)

        fields = [("Current Password", "_cur"), ("New Password", "_new"),
                  ("Confirm New Password", "_cnf")]
        for label, attr in fields:
            row = ctk.CTkFrame(form, fg_color="transparent")
            row.pack(fill="x", padx=12, pady=6)
            ctk.CTkLabel(row, text=label + ":", width=180, anchor="w",
                         font=("Segoe UI", 12)).pack(side="left")
            var = tk.StringVar()
            ctk.CTkEntry(row, textvariable=var, width=180, show="*").pack(side="left")
            setattr(self, attr, var)

        self._msg = ctk.CTkLabel(self, text="", font=("Segoe UI", 11),
                                 text_color="#e74c3c")
        self._msg.pack(pady=4)

        btn_row = ctk.CTkFrame(self, fg_color="transparent")
        btn_row.pack(pady=4)
        ctk.CTkButton(btn_row, text="Update Password", width=140,
                      fg_color="#1a6b3a", hover_color="#145530",
                      command=self._update).pack(side="left", padx=8)
        ctk.CTkButton(btn_row, text="Cancel", width=90,
                      fg_color="gray30", hover_color="gray20",
                      command=self.destroy).pack(side="left", padx=8)

    def _update(self):
        lic = load_license()
        if lic is None:
            self._msg.configure(text="No account found.")
            return
        if not verify_password(self._cur.get(), lic.get("password_hash", "")):
            self._msg.configure(text="Current password is incorrect.")
            return
        if len(self._new.get()) < 6:
            self._msg.configure(text="New password must be at least 6 characters.")
            return
        if self._new.get() != self._cnf.get():
            self._msg.configure(text="New passwords do not match.")
            return
        lic["password_hash"] = hash_password(self._new.get())
        save_license(lic)
        self._msg.configure(text="Password updated successfully.", text_color="#27ae60")
        self.after(1500, self.destroy)


# ═════════════════════════════════════════════════════════════════════════════
# HOME TAB panels
# ═════════════════════════════════════════════════════════════════════════════

class ActivationPanel(ctk.CTkScrollableFrame):
    """Registration / activation panel — the first thing new users see."""

    _CONSENT_TEXT = (
        "CONSENT NOTICE — Please read carefully before proceeding.\n\n"
        "PP Tulshyan & Co ('Data Fiduciary') will collect and store the following personal data:\n"
        "  • Email ID and Mobile Number — for identity verification and OTP delivery\n"
        "  • Password (SHA-256 hash only; plaintext never stored)\n"
        "  • License and subscription details\n\n"
        "This data is stored locally on your device in AES-128 encrypted form. Your email and "
        "mobile number will be transmitted to PP Tulshyan & Co servers solely for OTP delivery "
        "and license code validation, as required for the legitimate purpose of software "
        "licensing under Section 7 of the Digital Personal Data Protection Act, 2023.\n\n"
        "You may withdraw consent at any time via Settings → Account → Withdraw Consent, "
        "after which all personal data will be permanently deleted from this device.\n\n"
        "By ticking the checkbox below you confirm that you have read and understood this notice "
        "and freely give your informed, specific consent to the data processing described above."
    )

    def __init__(self, parent, app_ref, **kw):
        super().__init__(parent, fg_color="#111111", corner_radius=0, **kw)
        self._app   = app_ref
        self._state = "activated" if (license_exists() and
                                      is_subscription_active(load_license() or {})) else "consent"
        self._consent_given = tk.BooleanVar(value=False)
        self._build()

    def _build(self):
        # ── Status badge ──────────────────────────────────────────────────────
        self._badge_frame = ctk.CTkFrame(self, fg_color="#0d2137", corner_radius=10)
        self._badge_frame.pack(fill="x", padx=14, pady=(14, 6))
        self._badge_lbl = ctk.CTkLabel(self._badge_frame, text="",
                                       font=("Segoe UI Semibold", 13))
        self._badge_lbl.pack(anchor="w", padx=14, pady=10)
        self._refresh_badge()

        if self._state == "activated":
            self._build_activated_view()
        else:
            self._build_consent_section()
            self._build_form_section()
            self._build_otp_section()
            self._update_sections()

    def _refresh_badge(self):
        lic = load_license()
        if lic and is_subscription_active(lic):
            plan = lic.get("plan", "Trial")
            dr   = days_remaining(lic)
            col  = "#27ae60" if plan == "Professional" else "#f39c12"
            txt  = f"  {plan} Plan  |  {dr} day(s) remaining  |  Expires: {lic.get('subscription_end','')}"
        else:
            col = "#e74c3c"
            txt = "  Not Activated — Please complete registration below"
        self._badge_lbl.configure(text=txt, text_color=col)

    def _build_activated_view(self):
        lic = load_license() or {}
        card = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        card.pack(fill="x", padx=14, pady=6)
        ctk.CTkLabel(card, text="Account Details",
                     font=("Segoe UI Semibold", 13)).pack(anchor="w", padx=12, pady=(10, 6))
        fields = [
            ("Email",            lic.get("email", "")),
            ("Mobile",           lic.get("phone", "")),
            ("Plan",             lic.get("plan", "")),
            ("Activation Code",  lic.get("activation_code", "")),
            ("Valid Until",      lic.get("subscription_end", "")),
            ("Consent Recorded", lic.get("consent_timestamp", "—")),
        ]
        for label, val in fields:
            row = ctk.CTkFrame(card, fg_color="transparent")
            row.pack(fill="x", padx=12, pady=3)
            ctk.CTkLabel(row, text=label + ":", font=("Segoe UI Semibold", 11),
                         width=160, anchor="w", text_color="gray60").pack(side="left")
            ctk.CTkLabel(row, text=val, font=("Segoe UI", 11),
                         text_color="#c0d8f0").pack(side="left")
        ctk.CTkFrame(card, height=8, fg_color="transparent").pack()
        ctk.CTkLabel(card, text="To change your plan, go to Settings → Activation.",
                     font=("Segoe UI", 10), text_color="gray45").pack(anchor="w", padx=12, pady=(0, 10))

    def _build_consent_section(self):
        self._consent_frame = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        ctk.CTkLabel(self._consent_frame, text="Step 1 of 3 — Read & Accept Consent",
                     font=("Segoe UI Semibold", 13)).pack(anchor="w", padx=12, pady=(10, 6))
        tb = ctk.CTkTextbox(self._consent_frame, height=200, font=("Segoe UI", 11),
                            fg_color="#141414", state="normal")
        tb.pack(fill="x", padx=12, pady=(0, 6))
        tb.insert("1.0", self._CONSENT_TEXT)
        tb.configure(state="disabled")
        row = ctk.CTkFrame(self._consent_frame, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=(0, 10))
        ctk.CTkCheckBox(row, text="I have read and I give my informed consent",
                        variable=self._consent_given,
                        command=self._update_sections,
                        font=("Segoe UI", 12)).pack(side="left")

    def _build_form_section(self):
        self._form_frame = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        ctk.CTkLabel(self._form_frame, text="Step 2 of 3 — Create Your Account",
                     font=("Segoe UI Semibold", 13)).pack(anchor="w", padx=12, pady=(10, 6))
        self._email_var = tk.StringVar()
        self._phone_var = tk.StringVar()
        self._pass_var  = tk.StringVar()
        for label, var, show in [("Email ID", self._email_var, ""),
                                  ("Mobile Number", self._phone_var, ""),
                                  ("Set Password", self._pass_var, "*")]:
            row = ctk.CTkFrame(self._form_frame, fg_color="transparent")
            row.pack(fill="x", padx=12, pady=5)
            ctk.CTkLabel(row, text=label + ":", font=("Segoe UI", 12),
                         width=160, anchor="w").pack(side="left", padx=(0, 8))
            ctk.CTkEntry(row, textvariable=var, width=320, show=show).pack(side="left")
        self._form_msg = ctk.CTkLabel(self._form_frame, text="",
                                      font=("Segoe UI", 11), text_color="#e74c3c")
        self._form_msg.pack(anchor="w", padx=12)
        self._send_otp_btn = ctk.CTkButton(
            self._form_frame, text="Send OTP", width=120,
            fg_color="#1a6b3a", hover_color="#145530",
            command=self._send_otp)
        self._send_otp_btn.pack(anchor="w", padx=12, pady=(4, 10))

    def _build_otp_section(self):
        self._otp_frame = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        ctk.CTkLabel(self._otp_frame, text="Step 3 of 3 — Verify OTP",
                     font=("Segoe UI Semibold", 13)).pack(anchor="w", padx=12, pady=(10, 6))
        ctk.CTkLabel(self._otp_frame,
                     text="A 5-digit OTP has been sent to your email and mobile number.",
                     font=("Segoe UI", 11), text_color="gray55").pack(anchor="w", padx=12)
        row = ctk.CTkFrame(self._otp_frame, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=8)
        ctk.CTkLabel(row, text="Enter OTP:", font=("Segoe UI", 12),
                     width=120, anchor="w").pack(side="left", padx=(0, 8))
        self._otp_var = tk.StringVar()
        ctk.CTkEntry(row, textvariable=self._otp_var, width=160).pack(side="left")
        self._otp_msg = ctk.CTkLabel(self._otp_frame, text="",
                                     font=("Segoe UI", 11), text_color="#e74c3c")
        self._otp_msg.pack(anchor="w", padx=12)
        ctk.CTkButton(self._otp_frame, text="Verify & Activate Trial",
                      width=180, fg_color="#1a6b3a", hover_color="#145530",
                      command=self._verify_otp).pack(anchor="w", padx=12, pady=(4, 10))

    def _update_sections(self):
        """Show/hide form and OTP sections based on current state."""
        consented = self._consent_given.get()
        # Consent frame always shown
        self._consent_frame.pack(fill="x", padx=14, pady=6)
        if consented:
            self._form_frame.pack(fill="x", padx=14, pady=6)
        else:
            self._form_frame.pack_forget()
            self._otp_frame.pack_forget()

    def _send_otp(self):
        email = self._email_var.get().strip()
        phone = self._phone_var.get().strip()
        pwd   = self._pass_var.get()
        if not email or "@" not in email:
            self._form_msg.configure(text="Please enter a valid email address.")
            return
        if not phone or len(phone) < 10:
            self._form_msg.configure(text="Please enter a valid mobile number (min 10 digits).")
            return
        if len(pwd) < 6:
            self._form_msg.configure(text="Password must be at least 6 characters.")
            return
        self._form_msg.configure(text="OTP sent! (Use: 12345 for this demo)", text_color="#27ae60")
        self._otp_frame.pack(fill="x", padx=14, pady=6)

    def _verify_otp(self):
        if not validate_otp(self._otp_var.get()):
            self._otp_msg.configure(text="Invalid OTP. Please try again.")
            return
        ts  = datetime.datetime.now(_IST).strftime("%Y-%m-%d %H:%M:%S IST")
        lic = create_trial_license(self._email_var.get(), self._phone_var.get(),
                                   self._pass_var.get(), ts)
        save_license(lic)
        cfg = load_config()
        cfg["logged_in"] = True
        save_config(cfg)
        self._app._on_activation_success()

    def refresh(self):
        """Rebuild panel after activation state change."""
        for w in self.winfo_children():
            w.destroy()
        self._state = "activated" if (license_exists() and
                                      is_subscription_active(load_license() or {})) else "consent"
        self._consent_given = tk.BooleanVar(value=False)
        self._build()


class LicenseInfoPanel(ctk.CTkScrollableFrame):
    def __init__(self, parent, **kw):
        super().__init__(parent, fg_color="#111111", corner_radius=0, **kw)
        self._build()

    def _build(self):
        _info_card(self, "License Information", "Details of your current license and plan.")
        lic = load_license() or {}
        card = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        card.pack(fill="x", padx=14, pady=6)
        fields = [
            ("Plan",             lic.get("plan", "Not activated")),
            ("Activation Code",  lic.get("activation_code", "—")),
            ("Licensed To",      lic.get("licensed_to", "—")),
            ("Subscription Start", lic.get("subscription_start", "—")),
            ("Subscription End",   lic.get("subscription_end", "—")),
            ("Days Remaining",   str(days_remaining(lic)) if lic else "—"),
            ("OTP Verified",     str(lic.get("otp_verified", "—"))),
        ]
        for label, val in fields:
            row = ctk.CTkFrame(card, fg_color="transparent")
            row.pack(fill="x", padx=14, pady=4)
            ctk.CTkLabel(row, text=label + ":", font=("Segoe UI Semibold", 12),
                         width=180, anchor="w", text_color="gray60").pack(side="left")
            ctk.CTkLabel(row, text=val, font=("Segoe UI", 12),
                         text_color="#c0d8f0").pack(side="left")
        ctk.CTkFrame(card, height=8, fg_color="transparent").pack()

    def refresh(self):
        for w in self.winfo_children(): w.destroy()
        self._build()


class SubscriptionPanel(ctk.CTkScrollableFrame):
    def __init__(self, parent, **kw):
        super().__init__(parent, fg_color="#111111", corner_radius=0, **kw)
        self._build()

    def _build(self):
        lic = load_license() or {}
        plan = lic.get("plan", "Not activated")
        dr   = days_remaining(lic)
        active = is_subscription_active(lic)

        if active:
            col = "#27ae60" if plan == "Professional" else "#f39c12"
            status_txt = f"{plan} — Active"
        else:
            col = "#e74c3c"
            status_txt = "Subscription Expired"

        badge = ctk.CTkFrame(self, fg_color="#0d2137", corner_radius=10)
        badge.pack(fill="x", padx=14, pady=(14, 6))
        ctk.CTkLabel(badge, text=status_txt, font=("Segoe UI Semibold", 18),
                     text_color=col).pack(anchor="w", padx=16, pady=(12, 2))
        ctk.CTkLabel(badge, text=f"{dr} day(s) remaining",
                     font=("Segoe UI", 13), text_color="gray60"
                     ).pack(anchor="w", padx=16, pady=(0, 12))

        plans_card = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        plans_card.pack(fill="x", padx=14, pady=6)
        ctk.CTkLabel(plans_card, text="Available Plans",
                     font=("Segoe UI Semibold", 13)).pack(anchor="w", padx=12, pady=(10, 6))
        plans = [
            ("Trial",        f"{TRIAL_DAYS} days", "Included on registration — full feature access"),
            ("Professional", f"{PROFESSIONAL_MONTHS} months", "Enter activation code in Settings → Activation"),
        ]
        for name, dur, desc in plans:
            row = ctk.CTkFrame(plans_card, fg_color="#0d1520", corner_radius=6)
            row.pack(fill="x", padx=12, pady=4)
            ctk.CTkLabel(row, text=f"{name}  ({dur})", font=("Segoe UI Semibold", 12),
                         text_color="#4fc3f7").pack(anchor="w", padx=10, pady=(6, 2))
            ctk.CTkLabel(row, text=desc, font=("Segoe UI", 11),
                         text_color="gray55").pack(anchor="w", padx=10, pady=(0, 6))
        ctk.CTkFrame(plans_card, height=6, fg_color="transparent").pack()

        if plan == "Trial" and active:
            tip = ctk.CTkFrame(self, fg_color="#1a2a0d", corner_radius=8)
            tip.pack(fill="x", padx=14, pady=6)
            ctk.CTkLabel(tip, text="Upgrade Tip",
                         font=("Segoe UI Semibold", 12), text_color="#a8d060"
                         ).pack(anchor="w", padx=12, pady=(8, 2))
            ctk.CTkLabel(tip,
                         text="To upgrade to Professional, go to Settings → Activation\n"
                              "and enter your activation code.",
                         font=("Segoe UI", 11), text_color="#7faa40",
                         justify="left").pack(anchor="w", padx=12, pady=(0, 10))

    def refresh(self):
        for w in self.winfo_children(): w.destroy()
        self._build()


class ManualGuidePanel(ctk.CTkScrollableFrame):
    def __init__(self, parent, **kw):
        super().__init__(parent, fg_color="#111111", corner_radius=0, **kw)
        self._build()

    def _build(self):
        _info_card(self, "Manual Guide",
                   "Complete reference for all tools, DPDP compliance notes, and FAQs.")
        tb = ctk.CTkTextbox(self, font=("Consolas", 10), fg_color="#141414",
                            state="normal", wrap="word")
        tb.pack(fill="both", expand=True, padx=14, pady=(4, 14))
        guide_path = Path(_ROOT) / "MANUAL_GUIDE.md"
        if guide_path.exists():
            tb.insert("1.0", guide_path.read_text(encoding="utf-8"))
        else:
            tb.insert("1.0", "MANUAL_GUIDE.md not found in application folder.")
        tb.configure(state="disabled")


# ═════════════════════════════════════════════════════════════════════════════
# SETTINGS TAB panels
# ═════════════════════════════════════════════════════════════════════════════

class GeneralSettingsPanel(ctk.CTkScrollableFrame):
    def __init__(self, parent, **kw):
        super().__init__(parent, fg_color="#111111", corner_radius=0, **kw)
        self._build()

    def _build(self):
        _info_card(self, "General Settings",
                   "Configure application-wide preferences. Settings are saved automatically.")
        card = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        card.pack(fill="x", padx=14, pady=6)
        ctk.CTkLabel(card, text="Default Output Folder",
                     font=("Segoe UI Semibold", 13)).pack(anchor="w", padx=12, pady=(10, 4))
        ctk.CTkLabel(card,
                     text="All tool outputs will be saved here instead of Desktop\\EfficientToolKitOutput.\n"
                          "Leave blank to use the default Desktop path.",
                     font=("Segoe UI", 11), text_color="gray55", justify="left"
                     ).pack(anchor="w", padx=12, pady=(0, 6))
        cfg = load_config()
        self._folder_var = tk.StringVar(value=cfg.get("default_output_folder", ""))
        row = ctk.CTkFrame(card, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=(0, 6))
        ctk.CTkEntry(row, textvariable=self._folder_var, width=350,
                     placeholder_text="e.g. D:\\ClientWork\\Outputs"
                     ).pack(side="left", padx=(0, 6))
        ctk.CTkButton(row, text="Browse", width=72,
                      command=self._browse).pack(side="left", padx=(0, 6))
        ctk.CTkButton(row, text="Save", width=62,
                      fg_color="#1a6b3a", hover_color="#145530",
                      command=self._save).pack(side="left", padx=(0, 6))
        ctk.CTkButton(row, text="📂 Open", width=72,
                      fg_color="gray25", hover_color="gray20",
                      command=self._open_folder).pack(side="left")
        self._save_msg = ctk.CTkLabel(card, text="", font=("Segoe UI", 11))
        self._save_msg.pack(anchor="w", padx=12, pady=(0, 6))

    def _browse(self):
        d = filedialog.askdirectory(title="Select default output folder")
        if d: self._folder_var.set(d)

    def _save(self):
        cfg = load_config()
        cfg["default_output_folder"] = self._folder_var.get().strip()
        save_config(cfg)
        self._save_msg.configure(text="Saved.", text_color="#27ae60")
        self.after(2000, lambda: self._save_msg.configure(text=""))

    def _open_folder(self):
        path = self._folder_var.get().strip()
        if path and os.path.isdir(path):
            os.startfile(path)
        else:
            self._save_msg.configure(
                text="Folder not set or does not exist.", text_color="#e74c3c")


class ActivationSettingsPanel(ctk.CTkScrollableFrame):
    def __init__(self, parent, app_ref, **kw):
        super().__init__(parent, fg_color="#111111", corner_radius=0, **kw)
        self._app = app_ref
        self._build()

    def _build(self):
        _info_card(self, "Activation",
                   "Enter your activation code to upgrade from Trial to Professional (12 months).")
        card = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        card.pack(fill="x", padx=14, pady=6)
        ctk.CTkLabel(card, text="Activation Code",
                     font=("Segoe UI Semibold", 13)).pack(anchor="w", padx=12, pady=(10, 6))
        row = ctk.CTkFrame(card, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=(0, 6))
        self._code_var = tk.StringVar()
        ctk.CTkEntry(row, textvariable=self._code_var, width=280,
                     placeholder_text="Enter activation code (e.g. ABCDE12345Z)"
                     ).pack(side="left", padx=(0, 8))
        ctk.CTkButton(row, text="Activate", width=100,
                      fg_color="#1a6b3a", hover_color="#145530",
                      command=self._activate).pack(side="left")
        self._msg = ctk.CTkLabel(card, text="", font=("Segoe UI", 11))
        self._msg.pack(anchor="w", padx=12, pady=(0, 10))

    def _activate(self):
        if not license_exists():
            self._app._show_login_required_popup()
            return
        code = self._code_var.get().strip()
        if not code:
            self._msg.configure(text="Please enter an activation code.", text_color="#e74c3c")
            return
        if not validate_activation_code(code):
            self._msg.configure(text="Invalid activation code. Please check and try again.",
                                text_color="#e74c3c")
            return
        lic = load_license()
        if lic is None:
            self._app._show_login_required_popup()
            return
        lic = upgrade_to_professional(lic, code)
        save_license(lic)
        self._app._on_activation_success()
        self._msg.configure(text="Activated! Professional plan active for 12 months.",
                            text_color="#27ae60")


class AccountSettingsPanel(ctk.CTkScrollableFrame):
    def __init__(self, parent, app_ref, **kw):
        super().__init__(parent, fg_color="#111111", corner_radius=0, **kw)
        self._app = app_ref
        self._build()

    def _build(self):
        _info_card(self, "Account",
                   "Manage your login session and account security.")
        lic = load_license() or {}
        # Account info
        info_card = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        info_card.pack(fill="x", padx=14, pady=6)
        ctk.CTkLabel(info_card, text="Logged In As",
                     font=("Segoe UI Semibold", 13)).pack(anchor="w", padx=12, pady=(10, 4))
        email = lic.get("email", "Not logged in")
        phone = lic.get("phone", "")
        ctk.CTkLabel(info_card, text=f"Email: {email}",
                     font=("Segoe UI", 12), text_color="#c0d8f0"
                     ).pack(anchor="w", padx=12, pady=2)
        if phone:
            ctk.CTkLabel(info_card, text=f"Mobile: {phone}",
                         font=("Segoe UI", 12), text_color="#c0d8f0"
                         ).pack(anchor="w", padx=12, pady=2)
        ctk.CTkFrame(info_card, height=8, fg_color="transparent").pack()

        # Actions
        action_card = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        action_card.pack(fill="x", padx=14, pady=6)
        ctk.CTkLabel(action_card, text="Account Actions",
                     font=("Segoe UI Semibold", 13)).pack(anchor="w", padx=12, pady=(10, 8))
        for text, cmd, color, hover in [
            ("Reset Password",    self._reset_password,    "#1a3a5c", "#1f538d"),
            ("Log Out",           self._logout,            "gray30",  "gray20"),
            ("Withdraw Consent",  self._withdraw_consent,  "#7f1d1d", "#991b1b"),
        ]:
            row = ctk.CTkFrame(action_card, fg_color="transparent")
            row.pack(fill="x", padx=12, pady=4)
            ctk.CTkButton(row, text=text, width=180,
                          fg_color=color, hover_color=hover,
                          command=cmd).pack(side="left")
            if text == "Withdraw Consent":
                ctk.CTkLabel(row,
                             text="  Deletes all personal data from this device",
                             font=("Segoe UI", 10), text_color="gray40").pack(side="left", padx=8)
            elif text == "Log Out":
                ctk.CTkLabel(row,
                             text="  You will need to log in again on next launch",
                             font=("Segoe UI", 10), text_color="gray40").pack(side="left", padx=8)
        ctk.CTkFrame(action_card, height=8, fg_color="transparent").pack()

    def _reset_password(self):
        ResetPasswordDialog(self)

    def _logout(self):
        cfg = load_config()
        cfg["logged_in"] = False
        save_config(cfg)
        self._app._on_logout()

    def _withdraw_consent(self):
        WithdrawConsentDialog(self, on_confirmed=self._do_withdraw)

    def _do_withdraw(self):
        delete_license()
        delete_config()
        self._app._on_withdraw_consent()


class CredentialsPanel(ctk.CTkScrollableFrame):
    def __init__(self, parent, **kw):
        super().__init__(parent, fg_color="#111111", corner_radius=0, **kw)
        self._build()

    def _build(self):
        _info_card(self, "Saved Credentials",
                   "Read-only view of saved license and activation data.\n"
                   "Sensitive values are masked for security.")
        lic = load_license() or {}
        card = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        card.pack(fill="x", padx=14, pady=6)
        ctk.CTkFrame(card, height=8, fg_color="transparent").pack()
        fields = [
            ("Email",            lic.get("email", "—")),
            ("Mobile",           lic.get("phone", "—")),
            ("Password",         "••••••••  (hashed, not shown)"),
            ("Plan",             lic.get("plan", "—")),
            ("Activation Code",  lic.get("activation_code", "—")),
            ("Subscription End", lic.get("subscription_end", "—")),
            ("Consent Timestamp", lic.get("consent_timestamp", "—")),
            ("Storage Location", str(APPDATA_DIR)),
            ("Encryption",       "Fernet AES-128  |  Key: session.bin"),
        ]
        for label, val in fields:
            row = ctk.CTkFrame(card, fg_color="transparent")
            row.pack(fill="x", padx=14, pady=3)
            ctk.CTkLabel(row, text=label + ":", font=("Segoe UI Semibold", 11),
                         width=200, anchor="w", text_color="gray55").pack(side="left")
            ctk.CTkLabel(row, text=val, font=("Segoe UI", 11),
                         text_color="#c0d8f0", wraplength=380, justify="left").pack(side="left")

        # Open AppData folder button
        btn_row = ctk.CTkFrame(card, fg_color="transparent")
        btn_row.pack(fill="x", padx=14, pady=(6, 10))
        ctk.CTkButton(btn_row, text="📂 Open AppData Folder", width=190,
                      fg_color="gray25", hover_color="gray20",
                      command=self._open_appdata).pack(side="left")
        ctk.CTkLabel(btn_row,
                     text="  Opens %APPDATA%\\EfficientToolKit\\ in Explorer",
                     font=("Segoe UI", 10), text_color="gray40").pack(side="left")

    def _open_appdata(self):
        if APPDATA_DIR.exists():
            os.startfile(str(APPDATA_DIR))

    def refresh(self):
        for w in self.winfo_children(): w.destroy()
        self._build()


# ═════════════════════════════════════════════════════════════════════════════
# DPDP COMPLIANCE TAB panels
# ═════════════════════════════════════════════════════════════════════════════

_DPDP_OVERVIEW = """THE DIGITAL PERSONAL DATA PROTECTION ACT, 2023

The Digital Personal Data Protection Act, 2023 (DPDP Act) is India's principal data protection legislation. Enacted on 11 August 2023, it establishes a framework for the lawful processing of personal data of Indian citizens and creates accountability obligations for organisations that collect or process such data.

KEY DEFINITIONS
─────────────────────────────────────────────────
Personal Data     — Any data about an individual who is identifiable by or in relation to such data
Data Principal    — The individual to whom the personal data relates (i.e., you, the user)
Data Fiduciary    — Any entity that determines the purpose and means of processing personal data
                    (PP Tulshyan & Co acts as Data Fiduciary for the data collected during registration)
Consent           — A free, specific, informed, unconditional, and unambiguous indication of agreement

PENALTIES FOR NON-COMPLIANCE
─────────────────────────────────────────────────
• Breach of data security safeguards        → Up to ₹250 crore
• Failure to notify data breach             → Up to ₹200 crore
• Violation of children's data provisions   → Up to ₹200 crore
• Breach of other provisions                → Up to ₹50 crore per violation

WHY THIS MATTERS FOR CA FIRMS
─────────────────────────────────────────────────
CA firms routinely process highly sensitive personal data:
  • PAN numbers, Aadhaar numbers (UIDAI data)
  • Bank account details, income figures, tax computations
  • Balance sheets, profit & loss statements, audit workpapers
  • Client GST registration details and transaction histories

All of this qualifies as personal data under the DPDP Act. Using online file converters,
cloud storage tools, or unverified third-party software to process this data creates
significant legal liability for the firm.

EfficientToolKit is designed from the ground up to eliminate this risk.
"""

_DPDP_LOCAL_PROCESSING = """LOCAL FILE PROCESSING — HOW EFFICIENTTOOLKIT COMPLIES

All file operations performed through EfficientToolKit's tools (Excel, PDF, GST, etc.)
are executed entirely on your local machine. No file content, filename, or metadata is
transmitted to any server, API, or external service.

APPLICABLE DPDP ACT PROVISIONS
─────────────────────────────────────────────────
Section 4(1) — Lawful Processing
  Personal data may only be processed for a specific, clear, and lawful purpose.
  File operations are performed exclusively for the purpose of document management
  and professional accounting tasks — a clearly specified and legitimate purpose.

Section 4(2) — Consent or Legitimate Use
  Processing must be based on consent or a legitimate use case listed under Section 7.
  For file-processing tools, no client data is collected by the application — the user
  retains full custody of all files at all times.

Section 8(7) — Security Safeguards
  A Data Fiduciary must implement appropriate technical measures to ensure compliance.
  By processing all data on-device with no cloud dependency, EfficientToolKit eliminates
  the primary vector for data breaches — transmission to third-party servers.

Section 9(1) — Data Retention
  Personal data shall not be retained beyond the period necessary for the purpose.
  File operations are in-memory and temporary. Outputs are saved to the user's own
  machine. The application retains no copy of processed files.

COMPARISON: ONLINE TOOLS vs. EFFICIENTTOOLKIT
─────────────────────────────────────────────────
  Online PDF converter      → Files uploaded to remote server → Potential DPDP liability
  Cloud Excel tool          → Spreadsheet stored on third-party cloud → Potential breach
  EfficientToolKit          → All processing on your machine → Zero transmission risk

AUDIT TRAIL NOTE
─────────────────────────────────────────────────
If a client ever asks where their data was processed, the answer is unambiguous:
"On our firm's local machine only. No external service was involved."
This is the only answer fully compliant with data minimisation principles under the Act.
"""

_DPDP_DATA_WE_STORE = """DATA WE COLLECT & WHY — FULL DISCLOSURE

This section covers only the data collected during registration and license management.
No client file data is collected by this application at any time.

PERSONAL DATA COLLECTED AT REGISTRATION
─────────────────────────────────────────────────
  Email ID       — For OTP delivery and license identity verification
  Mobile Number  — For OTP delivery
  Password       — Stored as SHA-256 hash only; plaintext is never stored or transmitted
  Activation Code — For license plan verification
  Subscription dates — For managing access duration

WHERE IT IS STORED
─────────────────────────────────────────────────
  Locally on your device in an AES-128 encrypted file:
    %APPDATA%\\EfficientToolKit\\license.json  (encrypted content)
    %APPDATA%\\EfficientToolKit\\session.bin   (encryption key)

WHEN DATA IS TRANSMITTED
─────────────────────────────────────────────────
  Your email and mobile number are transmitted to PP Tulshyan & Co servers ONLY:
    1. When you click "Send OTP" during registration (to generate and send the OTP)
    2. When you enter an activation code (to validate it against our license database)

  No other transmission occurs. File content is NEVER transmitted.

APPLICABLE DPDP ACT PROVISIONS
─────────────────────────────────────────────────
Section 6 — Notice
  Before collecting personal data, the Data Fiduciary must provide a clear notice
  describing the data collected, its purpose, and how rights may be exercised.
  → This notice is displayed on the consent screen before registration begins.

Section 7(b) — Consent
  Processing must be based on free, specific, informed, unconditional, and unambiguous
  consent of the data principal.
  → We obtain explicit consent via a checkbox on the registration screen.

Section 7(3) — Ease of Withdrawal
  Consent must be as easy to withdraw as to give.
  → Withdrawal is available in Settings → Account → Withdraw Consent, one click away.

Section 8(7) — Security Safeguards
  Appropriate technical measures must be in place to protect personal data.
  → Data is encrypted using Fernet (AES-128) with a local key file.

Section 8(5)(6) — Data Minimisation & Retention
  Only data necessary for the purpose shall be collected and retained.
  → We collect only email, phone, and password hash. No name, address, or other
    identifying information is required or stored.

OUR COMMITMENT
─────────────────────────────────────────────────
PP Tulshyan & Co does not sell, share, rent, or trade your personal data with any
third party. Data shared with our servers during OTP and activation is used solely
for the described purpose and is not used for marketing, profiling, or analytics.
"""

_DPDP_RIGHTS = """YOUR RIGHTS UNDER THE DPDP ACT, 2023

As a Data Principal, Section 13 of the DPDP Act grants you the following rights
with respect to your personal data processed by PP Tulshyan & Co.

─────────────────────────────────────────────────
Section 13(1)(a) — RIGHT TO ACCESS INFORMATION
─────────────────────────────────────────────────
You have the right to know:
  • A summary of the personal data being processed
  • The identities of all third parties with whom data has been shared
  • Any other information prescribed under the Act

To exercise: Contact the Grievance Officer (details below). We will respond within 48 hours.

─────────────────────────────────────────────────
Section 13(2) — RIGHT TO CORRECTION AND ERASURE
─────────────────────────────────────────────────
You have the right to:
  • Correct inaccurate or misleading personal data
  • Complete incomplete personal data
  • Update personal data that is no longer accurate
  • Erase personal data that is no longer necessary for the purpose it was collected

To exercise locally: Settings → Account → Withdraw Consent (erases all data from device).
To exercise with our servers: Contact the Grievance Officer.

─────────────────────────────────────────────────
Section 13(3) — RIGHT TO GRIEVANCE REDRESSAL
─────────────────────────────────────────────────
You have the right to have grievances related to your personal data addressed
by PP Tulshyan & Co within the period prescribed under the Act.

Grievance Officer Contact (see panel below).

─────────────────────────────────────────────────
Section 13(4) — RIGHT TO NOMINATE
─────────────────────────────────────────────────
You have the right to nominate any other individual who shall, in the event of
death or incapacity, exercise your rights under the Act.

─────────────────────────────────────────────────
Section 14 — RIGHT TO WITHDRAW CONSENT
─────────────────────────────────────────────────
You may withdraw your consent to data processing at any time. Upon withdrawal:
  • PP Tulshyan & Co must cease processing your personal data
  • All personal data stored on your device will be permanently deleted
  • You will lose access to EfficientToolKit until you re-register

To exercise: Settings → Account → Withdraw Consent → Type "I withdraw consent" → Confirm.

─────────────────────────────────────────────────
LIMITATION OF RIGHTS
─────────────────────────────────────────────────
Exercising certain rights (such as erasure) may prevent us from providing the
service, as the data is necessary for license verification. In such cases,
the application will require re-registration.
"""

_DPDP_CONSENT = f"""GRIEVANCE OFFICER & PRIVACY NOTICE

GRIEVANCE OFFICER DETAILS
─────────────────────────────────────────────────
Name    : {DEV_NAME}
Firm    : {DEV_FIRM}
Email   : {DEV_EMAIL}
Phone   : {DEV_PHONE}
Website : {DEV_WEBSITE}

To lodge a complaint or exercise your rights under the DPDP Act, contact the
Grievance Officer at the above email address. We commit to acknowledging your
complaint within 48 hours and resolving it within 30 days, or as prescribed
under the Act.

PRIVACY NOTICE SUMMARY
─────────────────────────────────────────────────
Data Fiduciary    : PP Tulshyan & Co
Purpose           : Software licensing and identity verification for EfficientToolKit
Data Collected    : Email ID, Mobile Number, Password Hash, License Details
Storage           : Locally on your device (AES-128 encrypted) + PP Tulshyan & Co servers
                    (email/phone transmitted only during OTP and activation)
Retention Period  : Until consent is withdrawn or subscription expires and is not renewed
Legal Basis       : Consent under Section 7(b) of the DPDP Act, 2023
Rights            : Access, Correction, Erasure, Grievance — contact Grievance Officer
Withdrawal        : Settings → Account → Withdraw Consent

CONSENT RECORD
─────────────────────────────────────────────────
Your consent timestamp is stored in the encrypted license file on your device.
To view it: Home → License Information → Consent Timestamp.

UPDATES TO THIS NOTICE
─────────────────────────────────────────────────
If this Privacy Notice is updated in a material way, we will notify you within
the application on your next launch and obtain fresh consent where required
under applicable law.

─────────────────────────────────────────────────
EfficientToolKit v1.0.0  |  PP Tulshyan & Co  |  {DEV_EMAIL}
"""


class _DPDPTextPanel(ctk.CTkScrollableFrame):
    """Generic scrollable text panel for DPDP sections."""

    def __init__(self, parent, title: str, text: str, **kw):
        super().__init__(parent, fg_color="#111111", corner_radius=0, **kw)
        _info_card(self, title, "")
        tb = ctk.CTkTextbox(self, font=("Consolas", 10), fg_color="#141414",
                            state="normal", wrap="word")
        tb.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        tb.insert("1.0", text)
        tb.configure(state="disabled")


class DPDPConsentPanel(ctk.CTkScrollableFrame):
    """Consent & Privacy Notice panel with Withdraw Consent button."""

    def __init__(self, parent, app_ref, **kw):
        super().__init__(parent, fg_color="#111111", corner_radius=0, **kw)
        self._app = app_ref
        self._build()

    def _build(self):
        _info_card(self, "Grievance Officer & Privacy Notice", "")
        tb = ctk.CTkTextbox(self, font=("Consolas", 10), fg_color="#141414",
                            state="normal", wrap="word", height=380)
        tb.pack(fill="x", padx=14, pady=(0, 6))
        tb.insert("1.0", _DPDP_CONSENT)
        tb.configure(state="disabled")

        # Consent record card
        lic = load_license() or {}
        ts  = lic.get("consent_timestamp", "No consent record found")
        rec = ctk.CTkFrame(self, fg_color="#1c1c1c", corner_radius=8)
        rec.pack(fill="x", padx=14, pady=6)
        ctk.CTkLabel(rec, text="Your Consent Record",
                     font=("Segoe UI Semibold", 13)).pack(anchor="w", padx=12, pady=(10, 4))
        ctk.CTkLabel(rec, text=f"Consent given: {ts}",
                     font=("Segoe UI", 12), text_color="#c0d8f0").pack(anchor="w", padx=12, pady=(0, 4))
        ctk.CTkLabel(rec,
                     text="This timestamp is stored in your encrypted license file on this device.",
                     font=("Segoe UI", 10), text_color="gray45").pack(anchor="w", padx=12, pady=(0, 10))

        # Withdraw consent button
        warn = ctk.CTkFrame(self, fg_color="#2a0d0d", corner_radius=8)
        warn.pack(fill="x", padx=14, pady=6)
        ctk.CTkLabel(warn, text="Withdraw Consent",
                     font=("Segoe UI Semibold", 13), text_color="#e74c3c"
                     ).pack(anchor="w", padx=12, pady=(10, 4))
        ctk.CTkLabel(warn,
                     text="Clicking this button will permanently delete all your personal data from this\n"
                          "device, including your license and subscription. This cannot be undone.",
                     font=("Segoe UI", 11), text_color="#c07060", justify="left"
                     ).pack(anchor="w", padx=12, pady=(0, 8))
        ctk.CTkButton(warn, text="I Withdraw My Consent", width=200,
                      fg_color="#7f1d1d", hover_color="#991b1b",
                      command=self._withdraw).pack(anchor="w", padx=12, pady=(0, 12))

    def _withdraw(self):
        WithdrawConsentDialog(self, on_confirmed=self._do_withdraw)

    def _do_withdraw(self):
        delete_license()
        delete_config()
        self._app._on_withdraw_consent()


class AboutWindow(ctk.CTkToplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("About EfficientToolKit")
        self.geometry("560x620")
        self.resizable(False, False)
        self.grab_set()
        self._build()

    def _build(self):
        ctk.CTkLabel(self, text="EfficientToolKit",
                     font=("Segoe UI Semibold", 22),
                     text_color="#4fc3f7").pack(pady=(20, 2))
        ctk.CTkLabel(self, text=f"Version {APP_VERSION}",
                     font=("Segoe UI", 12), text_color="gray60").pack()

        ctk.CTkFrame(self, height=2, fg_color="#1f538d").pack(fill="x", padx=40, pady=12)

        # Developer / contact info
        contact_rows = [
            ("Developer", DEV_NAME),
            ("Firm",      DEV_FIRM),
            ("Email",     DEV_EMAIL),
            ("Mobile",    DEV_PHONE),
        ]
        for label, val in contact_rows:
            row = ctk.CTkFrame(self, fg_color="transparent")
            row.pack(fill="x", padx=50, pady=2)
            ctk.CTkLabel(row, text=label + ":", font=("Segoe UI Semibold", 12),
                         width=90, anchor="w").pack(side="left")
            ctk.CTkLabel(row, text=val, font=("Segoe UI", 12),
                         text_color="#cce4ff", anchor="w").pack(side="left")

        # Website button
        web_row = ctk.CTkFrame(self, fg_color="transparent")
        web_row.pack(fill="x", padx=50, pady=4)
        ctk.CTkLabel(web_row, text="Website:", font=("Segoe UI Semibold", 12),
                     width=90, anchor="w").pack(side="left")
        ctk.CTkLabel(web_row, text=DEV_WEBSITE, font=("Segoe UI", 12),
                     text_color="#cce4ff", anchor="w").pack(side="left", padx=(0, 10))
        ctk.CTkButton(web_row, text="Go To Website", width=110, height=26,
                      font=("Segoe UI", 10), fg_color="#1a3a5c", hover_color="#1f538d",
                      command=lambda: webbrowser.open(_WEBSITE_URL)).pack(side="left")

        ctk.CTkFrame(self, height=2, fg_color="#1f538d").pack(fill="x", padx=40, pady=12)

        # Social media
        ctk.CTkLabel(self, text="Connect With Us",
                     font=("Segoe UI Semibold", 13),
                     text_color="#4fc3f7").pack(pady=(0, 6))
        for name, url in _SOCIAL:
            row = ctk.CTkFrame(self, fg_color="transparent")
            row.pack(fill="x", padx=50, pady=3)
            ctk.CTkLabel(row, text=name + ":", font=("Segoe UI Semibold", 12),
                         width=100, anchor="w").pack(side="left")
            ctk.CTkLabel(row, text=url, font=("Segoe UI", 10),
                         text_color="gray55", anchor="w").pack(side="left", padx=(0, 8))
            ctk.CTkButton(row, text="Open", width=60, height=24,
                          font=("Segoe UI", 10), fg_color="#1a3a5c", hover_color="#1f538d",
                          command=lambda u=url: webbrowser.open(u)).pack(side="left")

        ctk.CTkFrame(self, height=2, fg_color="#1f538d").pack(fill="x", padx=40, pady=12)

        ctk.CTkButton(self, text="Close", width=100,
                      command=self.destroy).pack(pady=6)


# ── Main Application ──────────────────────────────────────────────────────────

_ALWAYS_ACCESSIBLE = {"Home", "Settings", "DPDP Compliance"}


class App(ctk.CTk):

    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE}  —  v{APP_VERSION}")
        self.geometry("1300x840")
        self.minsize(1050, 720)

        # ── App state ─────────────────────────────────────────────────────────
        state_info        = check_app_state()
        self._app_state   = state_info["state"]    # fresh|logged_out|active|expired
        self._license     = state_info["license"]
        self._cfg         = state_info["config"]
        self._activated   = self._app_state == "active"

        # ── Widget registries ─────────────────────────────────────────────────
        self._panels:        dict[str, object]         = {}
        self._sidebar_btns:  dict[str, ctk.CTkButton]  = {}
        self._active_key:    str                        = ""
        # Special-tab panel registries (name → widget)
        self._sp_panels:     dict[str, dict]            = {}   # tab → {panel_name: widget}
        self._sp_btns:       dict[str, dict]            = {}   # tab → {panel_name: btn}
        self._sp_active:     dict[str, str]             = {}   # tab → active panel name
        # Home panel refs for programmatic switching
        self._activation_panel: ActivationPanel | None  = None

        self._build()

    # ── Header + tabs ─────────────────────────────────────────────────────────
    def _build(self):
        hdr = ctk.CTkFrame(self, height=56, corner_radius=0, fg_color="#061220")
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        ctk.CTkLabel(hdr, text=f"  {APP_TITLE}",
                     font=("Segoe UI Semibold", 20),
                     text_color="#4fc3f7").pack(side="left", padx=10, pady=8)

        ctk.CTkButton(hdr, text="About", width=64, height=28,
                      font=("Segoe UI", 10),
                      fg_color="#1a3a5c", hover_color="#1f538d",
                      command=lambda: AboutWindow(self)).pack(side="right", padx=4)
        ctk.CTkButton(hdr, text="🌐 Website", width=84, height=28,
                      font=("Segoe UI", 10),
                      fg_color="#0d2137", hover_color="#1a3a5c",
                      command=lambda: webbrowser.open(_WEBSITE_URL)).pack(side="right", padx=4)

        # Plan badge
        self._plan_lbl = ctk.CTkLabel(hdr, text=self._plan_badge_text(),
                                      font=("Segoe UI Semibold", 10),
                                      text_color=self._plan_badge_color())
        self._plan_lbl.pack(side="right", padx=14)

        dev_txt = (f"  {DEV_NAME}   ·   {DEV_FIRM}   ·   "
                   f"✉ {DEV_EMAIL}   ·   ☎ {DEV_PHONE}   ·   🌐 {DEV_WEBSITE}")
        ctk.CTkLabel(hdr, text=dev_txt, font=("Segoe UI", 10),
                     text_color="gray55").pack(side="right", padx=6)

        # ── Tab view ──────────────────────────────────────────────────────────
        self._tabs = ctk.CTkTabview(
            self, anchor="nw",
            segmented_button_selected_color="#1f538d",
            segmented_button_selected_hover_color="#1a4f8c",
            command=self._on_tab_change)
        self._tabs.pack(fill="both", expand=True)

        # Home (always first)
        self._tabs.add("Home")
        self._build_special_tab("Home", self._make_home_panels)

        # Tool tabs from CATALOGUE
        for tab_name, tools in CATALOGUE.items():
            self._tabs.add(tab_name)
            self._build_tab(tab_name, tools)

        # Settings + DPDP (always last)
        self._tabs.add("Settings")
        self._build_special_tab("Settings", self._make_settings_panels)
        self._tabs.add("DPDP Compliance")
        self._build_special_tab("DPDP Compliance", self._make_dpdp_panels)

        # Start on Home
        self._tabs.set("Home")

    # ── Plan badge ────────────────────────────────────────────────────────────
    def _plan_badge_text(self) -> str:
        if not self._activated or not self._license:
            return "  Not Activated"
        plan = self._license.get("plan", "Trial")
        dr   = days_remaining(self._license)
        return f"  {plan}  |  {dr} day(s) remaining"

    def _plan_badge_color(self) -> str:
        if not self._activated: return "#e74c3c"
        return "#27ae60" if (self._license or {}).get("plan") == "Professional" else "#f39c12"

    def _refresh_badge(self):
        state_info      = check_app_state()
        self._app_state = state_info["state"]
        self._license   = state_info["license"]
        self._activated = self._app_state == "active"
        self._plan_lbl.configure(text=self._plan_badge_text(),
                                 text_color=self._plan_badge_color())

    # ── Tab locking ───────────────────────────────────────────────────────────
    def _on_tab_change(self):
        tab = self._tabs.get()
        if not self._activated and tab not in _ALWAYS_ACCESSIBLE:
            self._tabs.set("Home")
            self._sp_show("Home", "Activation")

    # ── Special tab builder ───────────────────────────────────────────────────
    def _build_special_tab(self, tab_name: str, make_panels):
        """
        Build a Home/Settings/DPDP tab.
        make_panels is a callable(content_frame) → dict{name: widget}.
        Widgets MUST be created with content_frame as their parent so that
        grid() places them inside it correctly.
        """
        container = self._tabs.tab(tab_name)
        container.grid_columnconfigure(1, weight=1)
        container.grid_rowconfigure(0, weight=1)

        sidebar = ctk.CTkScrollableFrame(container, width=198,
                                         fg_color="#0e0e0e", corner_radius=0)
        sidebar.grid(row=0, column=0, sticky="nsew")

        content = ctk.CTkFrame(container, fg_color="#111111", corner_radius=0)
        content.grid(row=0, column=1, sticky="nsew")
        content.grid_rowconfigure(0, weight=1)
        content.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(sidebar, text=tab_name.upper(),
                     font=("Segoe UI Semibold", 10),
                     text_color="gray40").pack(anchor="w", padx=10, pady=(14, 6))

        # Create panels NOW with content as their parent
        panels = make_panels(content)

        self._sp_panels[tab_name] = {}
        self._sp_btns[tab_name]   = {}
        self._sp_active[tab_name] = ""

        first = None
        for panel_name, widget in panels.items():
            # widget is already a child of content — just hide it for now
            widget.grid(row=0, column=0, sticky="nsew")
            widget.grid_remove()          # hide; _sp_show will reveal the first one
            self._sp_panels[tab_name][panel_name] = widget

            btn = ctk.CTkButton(
                sidebar, text=panel_name,
                anchor="w", width=186, height=34,
                font=("Segoe UI", 11),
                fg_color="transparent", text_color="#c0d0e0",
                hover_color="#152030",
                command=lambda tn=tab_name, pn=panel_name: self._sp_show(tn, pn))
            btn.pack(fill="x", padx=6, pady=2)
            self._sp_btns[tab_name][panel_name] = btn

            if first is None:
                first = panel_name

        if first:
            self._sp_show(tab_name, first)

    def _sp_show(self, tab_name: str, panel_name: str):
        # De-highlight previous button
        prev = self._sp_active.get(tab_name, "")
        if prev and prev in self._sp_btns.get(tab_name, {}):
            self._sp_btns[tab_name][prev].configure(
                fg_color="transparent", text_color="#c0d0e0")
        # Hide all panels for this tab
        for pw in self._sp_panels.get(tab_name, {}).values():
            pw.grid_remove()
        # Show the requested panel
        if panel_name in self._sp_panels.get(tab_name, {}):
            self._sp_panels[tab_name][panel_name].grid()   # restores saved geometry
            self._sp_active[tab_name] = panel_name
            self._sp_btns[tab_name][panel_name].configure(
                fg_color="#1a3a5c", text_color="white")

    # ── Panel factories ───────────────────────────────────────────────────────
    def _make_home_panels(self, content) -> dict:
        act = ActivationPanel(content, app_ref=self)
        self._activation_panel = act
        return {
            "Activation":   act,
            "License Info": LicenseInfoPanel(content),
            "Subscription": SubscriptionPanel(content),
            "Manual Guide": ManualGuidePanel(content),
        }

    def _make_settings_panels(self, content) -> dict:
        return {
            "General":     GeneralSettingsPanel(content),
            "Activation":  ActivationSettingsPanel(content, app_ref=self),
            "Account":     AccountSettingsPanel(content,    app_ref=self),
            "Credentials": CredentialsPanel(content),
        }

    def _make_dpdp_panels(self, content) -> dict:
        return {
            "Overview":          _DPDPTextPanel(content, "Overview — DPDP Act 2023",        _DPDP_OVERVIEW),
            "Local Processing":  _DPDPTextPanel(content, "Local File Processing Compliance", _DPDP_LOCAL_PROCESSING),
            "Data We Collect":   _DPDPTextPanel(content, "Data We Collect & Why",            _DPDP_DATA_WE_STORE),
            "Your Rights":       _DPDPTextPanel(content, "Your Rights Under DPDP Act",        _DPDP_RIGHTS),
            "Consent & Privacy": DPDPConsentPanel(content, app_ref=self),
        }

    # ── Tool tab builder (unchanged logic, extended for panel_class) ──────────
    def _build_tab(self, tab_name: str, tools: list):
        container = self._tabs.tab(tab_name)
        container.grid_columnconfigure(1, weight=1)
        container.grid_rowconfigure(0, weight=1)

        sidebar = ctk.CTkScrollableFrame(container, width=198,
                                         fg_color="#0e0e0e", corner_radius=0)
        sidebar.grid(row=0, column=0, sticky="nsew")

        content = ctk.CTkFrame(container, fg_color="#111111", corner_radius=0)
        content.grid(row=0, column=1, sticky="nsew")
        content.grid_rowconfigure(0, weight=1)
        content.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(sidebar, text=tab_name.upper(),
                     font=("Segoe UI Semibold", 10),
                     text_color="gray40").pack(anchor="w", padx=10, pady=(14, 6))

        first_key = None
        for tool in tools:
            key       = f"{tab_name}::{tool['name']}"
            panel_cls = tool.get("panel_class", ToolPanel)
            panel     = panel_cls(content, tool)
            self._panels[key] = panel

            btn = ctk.CTkButton(
                sidebar, text=tool["name"],
                anchor="w", width=186, height=34,
                font=("Segoe UI", 11),
                fg_color="transparent", text_color="#c0d0e0",
                hover_color="#152030",
                command=lambda k=key, tn=tab_name: self._show(k, tn))
            btn.pack(fill="x", padx=6, pady=2)
            self._sidebar_btns[key] = btn

            if first_key is None:
                first_key = key

        if first_key:
            self._show(first_key, tab_name)

    # ── Tool panel switching ──────────────────────────────────────────────────
    def _show(self, key: str, tab_name: str):
        if self._active_key and self._active_key in self._sidebar_btns:
            self._sidebar_btns[self._active_key].configure(
                fg_color="transparent", text_color="#c0d0e0")
        for k, p in self._panels.items():
            if k.startswith(tab_name + "::"):
                p.grid_forget()
        self._panels[key].grid(row=0, column=0, sticky="nsew")
        self._active_key = key
        self._sidebar_btns[key].configure(fg_color="#1a3a5c", text_color="white")

    # ── Callbacks from panels ─────────────────────────────────────────────────
    def _on_activation_success(self):
        """Called after successful OTP verification or activation code entry."""
        self._refresh_badge()
        self._refresh_home_panels()
        if self._activation_panel:
            self._activation_panel.refresh()

    def _on_logout(self):
        self._activated = False
        self._refresh_badge()
        self._tabs.set("Home")
        self._sp_show("Home", "Activation")

    def _on_withdraw_consent(self):
        self._activated = False
        self._license   = None
        self._refresh_badge()
        self._tabs.set("Home")
        if self._activation_panel:
            self._activation_panel.refresh()
        self._sp_show("Home", "Activation")

    def _refresh_home_panels(self):
        for name in ("License Info", "Subscription", "Credentials"):
            panel = self._sp_panels.get("Home", {}).get(name)
            if panel and hasattr(panel, "refresh"):
                panel.refresh()
        cred = self._sp_panels.get("Settings", {}).get("Credentials")
        if cred and hasattr(cred, "refresh"):
            cred.refresh()

    def _show_login_required_popup(self):
        dlg = ctk.CTkToplevel(self)
        dlg.title("Login Required")
        dlg.geometry("420x220")
        dlg.resizable(False, False)
        dlg.grab_set()
        ctk.CTkLabel(dlg, text="Please Log In First",
                     font=("Segoe UI Semibold", 16)).pack(pady=(24, 6))
        ctk.CTkLabel(dlg,
                     text="You must complete registration before entering an activation code.\n"
                          "Go to the Home tab to register.",
                     font=("Segoe UI", 11), text_color="gray55",
                     justify="center").pack(pady=(0, 16))
        row = ctk.CTkFrame(dlg, fg_color="transparent")
        row.pack()
        ctk.CTkButton(row, text="Go to Registration", width=150,
                      fg_color="#1a3a5c", hover_color="#1f538d",
                      command=lambda: [dlg.destroy(),
                                       self._tabs.set("Home"),
                                       self._sp_show("Home", "Activation")]
                      ).pack(side="left", padx=8)
        ctk.CTkButton(row, text="Cancel", width=90,
                      fg_color="gray30", hover_color="gray20",
                      command=dlg.destroy).pack(side="left", padx=8)


# ── entry point ───────────────────────────────────────────────────────────────
if __name__ == "__main__":
    app = App()
    app.mainloop()
