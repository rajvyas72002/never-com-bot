"""
non_never_un_bot  —  Meter Analysis Tool
=========================================
Module 1  |  Never Communicated Meters
  Sources : WFM → WC Consumer Installation  (CSV / Excel)
            WFM → DT Meter Installation     (CSV / Excel)
            HES → Communication Ever        (CSV / Excel)
  Logic   : VLOOKUP  "Scan New Meter Serial No"  (WC & DT)
                   vs "Meter Number"              (Comm Ever)
            Keep only #N/A  (meter NOT in Comm Ever = never communicated)
  Output  : Excel workbook   Never_Communicated_Report_<timestamp>.xlsx
              Sheet 1  "Never Communicated"  — all #NA  (Meter ID + Comm Type)
              Sheet 2  "GPRS"               — GPRS subset
              Sheet 3  "RF"                 — RF subset
              Sheet 4  "Summary"            — counts & breakdown
"""

import os, sys, threading, traceback
from datetime import datetime

import pandas as pd
import dearpygui.dearpygui as dpg

# ─── output folder = same dir as this script ─────────────────────────────────
SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
VALID_EXTS  = {".csv", ".xlsx", ".xls"}

# =============================================================================
#  STATE
# =============================================================================
_state = {
    "output_dir": None,        # selected output folder (None = same dir as script)
    "wc_path": None,
    "dt_path": None,
    "ce_path": None,
    "results": None,   # dict filled after analysis
    # Module 2
    "m2_nc_path":    None,   # HES — Non-Com-Ever file
    "m2_nms_path":   None,   # NMS — Meter(in) / nodes file
    "m2_rf_path":    None,   # Module 1 output  — RF+GPRS sheets (xlsx)
    "m2_results":    None,   # dict filled after m2 analysis
    # Module 3
    "m3_m2_path":    None,   # Module 2 output xlsx
    "m3_nic_path":   None,   # Smart NIC Activity file
    "m3_onm_path":   None,   # O&M Activity file
    "m3_results":    None,
    # Module 4
    "m4_noncom_path":  None,   # NonCom SmartNIC Report  (existing report)
    "m4_plan_path":    None,   # WC Smart NIC Planning file (MEG/planning serials with GPS)
    "m4_act_path":     None,   # WC Smart NIC Activity file (installed serials)
    "m4_results":      None,
    # Module 4.5  —  Need To Convert GPRS (Govt)
    "m45_report_path": None,   # Module 4 output report (NonCom_SmartNIC_P1P2_Report_*.xlsx)
    "m45_govt_path":   None,   # Govt meter list file (optional — pasted text is the other input)
    "m45_results":     None,
    # Module 5
    "m5_dt_path":   None,   # WFM — DT Meter Installation
    "m5_ce_path":   None,   # HES — Communication Ever
    "m5_results":   None,
    # Module 6
    "m6_gw_path":   None,   # WFM — Gateway Installation
    "m6_nms_path":  None,   # NMS — Gateway file
    "m6_results":   None,
    # Module 7
    "m7_nic_path":  None,   # WFM — Smart NIC Activity file
    "m7_gw_path":   None,   # NMS — Gateway file (sub_id)
    "m7_results":   None,
}

# =============================================================================
#  PALETTE
# =============================================================================
BG         = (240, 242, 248, 255)
SURF       = (250, 251, 255, 255)
SURF2      = (232, 236, 245, 255)
SURF3      = (218, 224, 238, 255)
BORDER     = (190, 198, 220, 255)
AMBER      = (210,  95,   0, 255)
AMBER2     = (235, 125,  20, 255)
GREEN      = ( 22, 140,  72, 255)
GREEN_BG   = (210, 240, 220, 255)
RED        = (196,  40,  30, 255)
BLUE       = ( 30, 110, 200, 255)
TEXT       = ( 22,  28,  50, 255)
MUTED      = (110, 120, 155, 255)
WHITE      = (255, 255, 255, 255)
LABEL      = ( 55,  70, 120, 255)

# =============================================================================
#  HELPERS
# =============================================================================
def _log(msg: str):
    try:
        prev = dpg.get_value("log_box")
        dpg.set_value("log_box", prev + msg + "\n")
        dpg.set_y_scroll("log_scroll", dpg.get_y_scroll_max("log_scroll"))
    except Exception:
        pass

def _progress(v: float, msg: str = "", ok: bool = True):
    try:
        dpg.set_value("prog_bar", v)
        dpg.configure_item("prog_bar", overlay=f"{int(v*100)}%  {msg}")
        col = GREEN if v >= 1.0 else (RED if not ok else AMBER)
        dpg.set_value("prog_lbl", f"  {msg}")
        dpg.configure_item("prog_lbl", color=col)
    except Exception:
        pass

def _set_stat(tag, val):
    try: dpg.set_value(tag, str(val))
    except Exception: pass

def _file_label(path):
    if not path: return "No file selected"
    try:
        sz = os.path.getsize(path) // 1024
        s  = f"{sz:,} KB" if sz < 1024 else f"{sz//1024:,} MB"
        return f"{os.path.basename(path)}   ({s})"
    except Exception:
        return os.path.basename(path)

def _get_out_dir():
    """Return the current output directory (user-chosen or script dir)."""
    return _state["output_dir"] or SCRIPT_DIR

def _browse_output():
    """Open a folder-picker dialog to choose the output directory."""
    import tkinter as tk
    from tkinter import filedialog
    root = tk.Tk(); root.withdraw()
    root.wm_attributes("-topmost", True); root.update()
    chosen = filedialog.askdirectory(
        parent=root,
        title="Select Output Folder",
        initialdir=_get_out_dir(),
    )
    root.destroy()
    if chosen:
        _state["output_dir"] = chosen
        try:
            dpg.set_value("lbl_out_dir", f"  {chosen}")
            dpg.configure_item("lbl_out_dir", color=GREEN)
        except Exception:
            pass

def _assign(slot, path):
    tag_map = {
        "wc":     "lbl_wc",
        "dt":     "lbl_dt",
        "ce":     "lbl_ce",
        "m2_nc":  "lbl_m2_nc",
        "m2_nms": "lbl_m2_nms",
        "m2_rf":  "lbl_m2_rf",
        "m3_m2":  "lbl_m3_m2",
        "m3_nic": "lbl_m3_nic",
        "m3_onm": "lbl_m3_onm",
        "m4_noncom":  "lbl_m4_noncom",
        "m4_plan":    "lbl_m4_plan",
        "m4_act":     "lbl_m4_act",

        "m45_report": "lbl_m45_report",
        "m45_govt":   "lbl_m45_govt",

        "m5_dt":  "lbl_m5_dt",
        "m5_ce":  "lbl_m5_ce",

        "m6_gw":  "lbl_m6_gw",
        "m6_nms": "lbl_m6_nms",

        "m7_nic": "lbl_m7_nic",
        "m7_gw":  "lbl_m7_gw",
    }
    _state[f"{slot}_path"] = path
    try:
        dpg.set_value(tag_map[slot], f"  {_file_label(path)}")
        dpg.configure_item(tag_map[slot], color=GREEN)
    except Exception:
        pass
    names = {
        "wc":     "WC Consumer",
        "dt":     "DT Meter",
        "ce":     "Comm Ever",
        "m2_nc":  "Non-Com-Ever",
        "m2_nms": "Meter(in) / Nodes",
        "m2_rf":  "Module 1 RF+GPRS sheet",
        "m3_m2":  "Module 2 Output",
        "m3_nic": "Smart NIC Activity",
        "m3_onm": "O&M Activity",
        "m4_noncom":  "NonCom SmartNIC Report  (Module 4)",
        "m4_plan":    "WC Smart NIC Planning  (Module 4)",
        "m4_act":     "WC Smart NIC Activity  (Module 4)",

        "m45_report": "NonCom/SmartNIC Report  (Module 4.5)",
        "m45_govt":   "Govt Meter List  (Module 4.5)",

        "m5_dt":  "DT Meter Installation  (Module 5)",
        "m5_ce":  "Communication Ever  (Module 5)",

        "m6_gw":  "Gateway Installation  (Module 6)",
        "m6_nms": "NMS Gateway  (Module 6)",

        "m7_nic": "Smart NIC Activity  (Module 7)",
        "m7_gw":  "NMS Gateway  (Module 7)",
    }
    _log(f"✔  {names.get(slot, slot)}: {os.path.basename(path)}")

def _open_browser(slot, title):
    import tkinter as tk
    from tkinter import filedialog
    root = tk.Tk(); root.withdraw()
    root.wm_attributes("-topmost", True); root.update()
    path = filedialog.askopenfilename(
        parent=root, title=title,
        filetypes=[("CSV & Excel", "*.csv *.xlsx *.xls"), ("All files", "*.*")],
    )
    root.destroy()
    if path and os.path.splitext(path)[1].lower() in VALID_EXTS:
        _assign(slot, path)
    elif path:
        _log(f"  Unsupported file type: {os.path.splitext(path)[1]}")

def _browse(slot, title):
    threading.Thread(target=_open_browser, args=(slot, title), daemon=True).start()

# =============================================================================
#  FILE READER
# =============================================================================
def _read_xlsx_fast(path, want_cols, progress_cb=None):
    """
    Stream an Excel file with openpyxl read_only mode, extracting ONLY
    the columns listed in want_cols (case-insensitive name match).
    Skips all other columns — much faster on wide files like the 458MB WC file.
    Automatically skips leading metadata rows (e.g. HES export title rows)
    by scanning until a row whose first cell matches a known header keyword.
    progress_cb(rows_read) called every 10,000 rows if provided.
    """
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows_iter = ws.iter_rows(values_only=True)

    # ── Auto-detect header row (skip metadata title rows) ─────────────────
    # Same keywords used in the CSV path's skip-detection logic
    _HEADER_KEYWORDS = {"meter", "scan", "communication", "serial", "response",
                        "slno", "node", "device", "activation"}

    raw_headers = None
    for row in rows_iter:
        first_raw = str(row[0]).strip() if row[0] is not None else ""
        first = first_raw.lower()
        # A real header cell is short AND starts with a keyword;
        # metadata/title rows are long sentences
        if len(first_raw) <= 50 and any(first.startswith(kw) for kw in _HEADER_KEYWORDS):
            raw_headers = [str(c).strip() if c is not None else "" for c in row]
            break

    if raw_headers is None:
        wb.close()
        return pd.DataFrame()

    lower_map   = {h.lower(): i for i, h in enumerate(raw_headers)}

    col_indices = []   # (output_name, source_index)
    for want in want_cols:
        idx = lower_map.get(want.lower())
        if idx is not None:
            col_indices.append((want, idx))

    if not col_indices:
        wb.close()
        # Return empty df — caller will report the missing column error
        return pd.DataFrame(columns=raw_headers[:5])

    out_names = [c[0] for c in col_indices]
    src_idxs  = [c[1] for c in col_indices]

    # Stream rows — only pluck the 2 needed values per row
    data = []
    for i, row in enumerate(rows_iter):
        data.append([str(row[j]).strip() if row[j] is not None else ""
                     for j in src_idxs])
        if progress_cb and i % 10_000 == 0 and i > 0:
            progress_cb(i)

    wb.close()
    return pd.DataFrame(data, columns=out_names)


def _read(path, want_cols=None, progress_cb=None):
    """Auto-detect CSV / Excel. Uses streaming for large Excel files.
    want_cols: list of column names to extract (Excel only, skips all others).
               If None, falls back to reading all columns.
    """
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xls"):
        if want_cols:
            return _read_xlsx_fast(path, want_cols=want_cols, progress_cb=progress_cb)
        # fallback for small Excel files with no want_cols specified
        # Auto-detect and skip metadata title rows (e.g. HES export header)
        _HEADER_KEYWORDS = {"meter", "scan", "communication", "serial", "response",
                            "slno", "node", "device", "activation"}
        import openpyxl as _opx
        _wb2 = _opx.load_workbook(path, read_only=True, data_only=True)
        _ws2 = _wb2.active
        _skip2 = 0
        for _r2 in _ws2.iter_rows(max_row=10, values_only=True):
            _first2 = str(_r2[0]).strip() if _r2[0] is not None else ""
            _f2_lower = _first2.lower()
            # A real header cell is short AND starts with a keyword;
            # title/metadata rows are long sentences or do not start with keywords
            _is_header = (len(_first2) <= 50 and
                          any(_f2_lower.startswith(kw) for kw in _HEADER_KEYWORDS))
            if _is_header:
                break
            _skip2 += 1
        _wb2.close()
        return pd.read_excel(path, skiprows=_skip2, dtype=str)
    # CSV — auto-detect metadata header block
    with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
        first = f.readline().lower()
    skip = 0 if any(k in first for k in
                    ["meter", "scan", "communication", "serial", "response",
                     "slno", "node", "device", "activation"]) else 4
    # For CSV, find the exact matching column names first, then pass to usecols
    # so pandas skips all other columns at the parser level — much faster on large CSVs
    if want_cols:
        import csv as _csv
        with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
            for _ in range(skip):
                f.readline()
            actual_headers = next(_csv.reader(f))
        actual_headers = [h.strip() for h in actual_headers]
        lower_map = {h.lower(): h for h in actual_headers}
        matched = [lower_map[w.lower()] for w in want_cols if w.lower() in lower_map]
        usecols = matched if matched else None
    else:
        usecols = None
    return pd.read_csv(path, skiprows=skip, dtype=str, usecols=usecols,
                       low_memory=False, encoding="utf-8-sig")

def _find_col(df, candidates):
    """Case-insensitive column search."""
    lmap = {c.lower().strip(): c for c in df.columns}
    for c in candidates:
        if c.lower() in lmap:
            return lmap[c.lower()]
    return None


# Shared output column order for Module 4 and Module 4.5 per-meter sheets.
# Any column from this list that doesn't exist on a given sheet is skipped
# (e.g. "In NMS" has no meaning for GPRS rows). Any column NOT in this list
# but present on the sheet is kept, appended after these — so nothing is
# ever silently dropped just because it wasn't anticipated here.
_M4_COLUMN_ORDER = [
    "Installation Date", "Latitude", "Longitude",
    "Circle Name", "Division Name", "Sub-Division Name",
    "Consumer Number (KNO)", "Account Number",
    "Meter ID", "Communication Type", "Gap", "Days",
    "Activation Status", "In NMS", "P1", "P2",
    "Smart NIC", "Smart NIC Status", "O&M",
    "Need To Convert GPRS (Govt)", "Remark",
]


def _reorder_columns(df, order=_M4_COLUMN_ORDER):
    """Reorder df's columns to match `order`. Columns in `order` that the
    sheet doesn't have are skipped. Columns the sheet has that aren't in
    `order` are kept, appended at the end in their original order."""
    present_in_order = [c for c in order if c in df.columns]
    leftover         = [c for c in df.columns if c not in order]
    return df[present_in_order + leftover]

# =============================================================================
#  MODULE 1  —  ANALYSIS
# =============================================================================
def run_analysis():
    dpg.configure_item("btn_run", enabled=False, label="  Processing…")
    dpg.configure_item("btn_dl",  enabled=False)
    dpg.set_value("log_box", "")
    _progress(0.0, "Starting…")

    try:
        wc_path = _state["wc_path"]
        dt_path = _state["dt_path"]
        ce_path = _state["ce_path"]

        missing = [n for n, p in
                   [("WC Consumer file", wc_path),
                    ("DT Meter file", dt_path),
                    ("Communication Ever file", ce_path)] if not p]
        if missing:
            _log("⚠  Please browse the following files first:")
            for m in missing: _log(f"   • {m}")
            _progress(0.0, "Files missing", ok=False)
            return

        # ── 1. Load Communication Ever ─────────────────────────────────────
        _log("━" * 52)
        _log("STEP 1  Loading Communication Ever  (HES)…")
        _progress(0.05, "Loading Comm Ever…")

        ce_df = _read(ce_path)
        ce_df.columns = [c.strip() for c in ce_df.columns]
        ce_col = _find_col(ce_df, ["Meter Number", "MeterNumber",
                                    "meter_number", "Meter No"])
        if not ce_col:
            _log(f"  ERROR — 'Meter Number' column not found.")
            _log(f"  Columns present: {list(ce_df.columns)[:8]}")
            _progress(0.0, "Column error", ok=False); return

        ce_ids = set(ce_df[ce_col].astype(str).str.strip())
        _log(f"  ✔  {len(ce_ids):,} unique meters in Comm Ever")
        _progress(0.15, f"Comm Ever: {len(ce_ids):,}")

        # ── 2. Load WC Consumer ────────────────────────────────────────────
        _log("━" * 52)
        _log("STEP 2  Loading WC Consumer Installation  (WFM)…")
        _log("        Large Excel file — streaming row by row, please wait…")
        _progress(0.18, "Loading WC  (streaming)…")

        def _wc_progress(rows):
            _progress(0.18 + min(rows / 400_000, 1.0) * 0.28,
                      f"Loading WC…  {rows:,} rows read")
            _log(f"  …{rows:,} rows read")

        wc_df = _read(wc_path,
                     want_cols=["Scan New Meter Serial No",
                                "Communication Type",
                                "Installation Date & Time",
                                "Geo Location",
                                "Consumer Number (KNO)",
                                "Consumer Number",
                                "Circle Name",
                                "Division Name",
                                "Sub-Division Name",
                                "Account Number"],
                     progress_cb=_wc_progress)
        wc_df.columns = [c.strip() for c in wc_df.columns]
        wc_mid   = _find_col(wc_df, ["Scan New Meter Serial No",
                                      "New Meter Serial No", "Meter Serial No"])
        wc_ct    = _find_col(wc_df, ["Communication Type", "Comm Type"])
        wc_inst  = _find_col(wc_df, ["Installation Date & Time",
                                      "Installation Date"])
        wc_kno   = _find_col(wc_df, ["Consumer Number (KNO)", "Consumer Number",
                                      "ConsumerNumber", "KNO", "Consumer No"])
        wc_cir   = _find_col(wc_df, ["Circle Name", "CircleName", "Circle"])
        wc_div   = _find_col(wc_df, ["Division Name", "DivisionName", "Division"])
        wc_sdiv  = _find_col(wc_df, ["Sub-Division Name", "SubDivisionName",
                                      "Sub Division Name", "SubDivision"])
        wc_acct  = _find_col(wc_df, ["Account Number", "AccountNumber",
                                      "Account No", "Acc No"])
        if not wc_mid or not wc_ct:
            _log(f"  ERROR — required columns not found in WC file.")
            _log(f"  Need: 'Scan New Meter Serial No', 'Communication Type'")
            _log(f"  Found: {list(wc_df.columns)[:8]}")
            _progress(0.0, "Column error", ok=False); return

        wc_cols = [wc_mid, wc_ct]
        if wc_inst: wc_cols.append(wc_inst)
        wc_clean = wc_df[wc_cols].copy()
        if wc_inst:
            wc_clean.columns = ["Meter ID", "Communication Type",
                                 "Installation Date & Time"]
        else:
            wc_clean.columns = ["Meter ID", "Communication Type"]
            wc_clean["Installation Date & Time"] = ""
        wc_clean["Meter ID"] = wc_clean["Meter ID"].astype(str).str.strip()
        wc_clean["_src"] = "WC"

        # ── Extra info columns from WC ────────────────────────────────────
        wc_clean["Consumer Number (KNO)"] = (
            wc_df[wc_kno].astype(str).str.strip().str.split(".").str[0]
            if wc_kno else "")
        wc_clean["Circle Name"]       = wc_df[wc_cir].astype(str).str.strip()  if wc_cir  else ""
        wc_clean["Division Name"]     = wc_df[wc_div].astype(str).str.strip()  if wc_div  else ""
        wc_clean["Sub-Division Name"] = wc_df[wc_sdiv].astype(str).str.strip() if wc_sdiv else ""
        wc_clean["Account Number"]    = (
            wc_df[wc_acct].astype(str).str.strip().str.split(".").str[0]
            if wc_acct else "")
        _log(f"  ✔  Extra cols — KNO:{bool(wc_kno)}  Circle:{bool(wc_cir)}  "
             f"Div:{bool(wc_div)}  SubDiv:{bool(wc_sdiv)}  Acct:{bool(wc_acct)}")

        # ── Parse Geo Location  →  Latitude / Longitude ───────────────────
        wc_geo = _find_col(wc_df, ["Geo Location", "GeoLocation", "geo_location"])
        if wc_geo:
            def _parse_geo(s):
                """Extract lat, lon from 'lat,lon[,alt]' strings."""
                s = str(s).strip()
                if not s or s.lower() in ("nan", "none", ""):
                    return pd.Series({"Latitude": "", "Longitude": ""})
                parts = [p.strip() for p in s.split(",")]
                try:
                    lat = f"{float(parts[0]):.7f}" if len(parts) >= 1 else ""
                    lon = f"{float(parts[1]):.7f}" if len(parts) >= 2 else ""
                except (ValueError, IndexError):
                    lat, lon = "", ""
                return pd.Series({"Latitude": lat, "Longitude": lon})

            geo_parsed = wc_df[wc_geo].apply(_parse_geo)
            wc_clean["Latitude"]  = geo_parsed["Latitude"].values
            wc_clean["Longitude"] = geo_parsed["Longitude"].values
            _log(f"  ✔  Geo Location parsed → Latitude / Longitude columns added")
        else:
            wc_clean["Latitude"]  = ""
            wc_clean["Longitude"] = ""
            _log("  ℹ  'Geo Location' column not found in WC file — Latitude/Longitude will be blank")

        _log(f"  ✔  {len(wc_clean):,} rows loaded from WC")
        _progress(0.50, f"WC loaded: {len(wc_clean):,}")

        # ── 3. Load DT Meter ───────────────────────────────────────────────
        _log("━" * 52)
        _log("STEP 3  Loading DT Meter Installation  (WFM)…")
        _progress(0.55, "Loading DT…")

        dt_df = _read(dt_path,
                     want_cols=["Scan New Meter Serial No",
                                "Communication Type",
                                "Installation Date & Time",
                                "Geo Location",
                                "Circle Name",
                                "Division Name",
                                "Sub-Division Name"])
        dt_df.columns = [c.strip() for c in dt_df.columns]
        dt_mid   = _find_col(dt_df, ["Scan New Meter Serial No",
                                      "New Meter Serial No", "Meter Serial No"])
        dt_ct    = _find_col(dt_df, ["Communication Type", "Comm Type"])
        dt_inst  = _find_col(dt_df, ["Installation Date & Time",
                                      "Installation Date"])
        dt_cir   = _find_col(dt_df, ["Circle Name", "CircleName", "Circle"])
        dt_div   = _find_col(dt_df, ["Division Name", "DivisionName", "Division"])
        dt_sdiv  = _find_col(dt_df, ["Sub-Division Name", "SubDivisionName",
                                      "Sub Division Name", "SubDivision"])
        if not dt_mid or not dt_ct:
            _log(f"  ERROR — required columns not found in DT file.")
            _progress(0.0, "Column error", ok=False); return

        dt_cols = [dt_mid, dt_ct]
        if dt_inst: dt_cols.append(dt_inst)
        dt_clean = dt_df[dt_cols].copy()
        if dt_inst:
            dt_clean.columns = ["Meter ID", "Communication Type",
                                 "Installation Date & Time"]
        else:
            dt_clean.columns = ["Meter ID", "Communication Type"]
            dt_clean["Installation Date & Time"] = ""
        dt_clean["Meter ID"] = dt_clean["Meter ID"].astype(str).str.strip()
        dt_clean["_src"] = "DT"

        # ── Extra info columns from DT (KNO & Account not present in DT file) ─
        dt_clean["Consumer Number (KNO)"] = ""   # not in DT file
        dt_clean["Circle Name"]       = dt_df[dt_cir].astype(str).str.strip()  if dt_cir  else ""
        dt_clean["Division Name"]     = dt_df[dt_div].astype(str).str.strip()  if dt_div  else ""
        dt_clean["Sub-Division Name"] = dt_df[dt_sdiv].astype(str).str.strip() if dt_sdiv else ""
        dt_clean["Account Number"]    = ""       # not in DT file
        _log(f"  ✔  Extra cols — KNO: N/A (DT)  Circle:{bool(dt_cir)}  "
             f"Div:{bool(dt_div)}  SubDiv:{bool(dt_sdiv)}  Acct: N/A (DT)")

        # ── Parse Geo Location  →  Latitude / Longitude ───────────────────
        dt_geo = _find_col(dt_df, ["Geo Location", "GeoLocation", "geo_location"])
        if dt_geo:
            def _parse_geo_dt(s):
                s = str(s).strip()
                if not s or s.lower() in ("nan", "none", ""):
                    return pd.Series({"Latitude": "", "Longitude": ""})
                parts = [p.strip() for p in s.split(",")]
                try:
                    lat = f"{float(parts[0]):.7f}" if len(parts) >= 1 else ""
                    lon = f"{float(parts[1]):.7f}" if len(parts) >= 2 else ""
                except (ValueError, IndexError):
                    lat, lon = "", ""
                return pd.Series({"Latitude": lat, "Longitude": lon})

            geo_parsed_dt = dt_df[dt_geo].apply(_parse_geo_dt)
            dt_clean["Latitude"]  = geo_parsed_dt["Latitude"].values
            dt_clean["Longitude"] = geo_parsed_dt["Longitude"].values
            _log(f"  ✔  Geo Location parsed → Latitude / Longitude columns added")
        else:
            dt_clean["Latitude"]  = ""
            dt_clean["Longitude"] = ""
            _log("  ℹ  'Geo Location' column not found in DT file — Latitude/Longitude will be blank")

        _log(f"  ✔  {len(dt_clean):,} rows loaded from DT")
        _progress(0.65, f"DT loaded: {len(dt_clean):,}")

        # ── 4. Combine & deduplicate ───────────────────────────────────────
        _log("━" * 52)
        _log("STEP 4  Combining WC + DT (deduplicating)…")
        _progress(0.70, "Combining…")

        combined = pd.concat([wc_clean, dt_clean], ignore_index=True)
        # fill NaN in extra cols from DT rows (DT may not have them, WC wins on dedup)
        for _ec in ["Consumer Number (KNO)", "Circle Name",
                    "Division Name", "Sub-Division Name", "Account Number"]:
            if _ec not in combined.columns:
                combined[_ec] = ""
            combined[_ec] = combined[_ec].fillna("").replace("nan", "")
        before_dedup = len(combined)
        combined = combined.drop_duplicates(subset=["Meter ID"], keep="first")
        dupes = before_dedup - len(combined)
        _log(f"  ✔  Total combined: {before_dedup:,}  |  "
             f"Duplicates removed: {dupes:,}  |  Unique: {len(combined):,}")
        _progress(0.75, f"Combined: {len(combined):,}")

        # ── 4b. Compute Installation Date, Gap, Days (aging) columns ────────
        _log("━" * 52)
        _log("STEP 4b  Computing Installation Date, Gap & Aging groups…")

        today = pd.Timestamp(datetime.now().date())

        def _parse_inst_date(s):
            s = str(s).strip()
            if not s or s.lower() in ("nan", "none", ""):
                return pd.NaT
            # Format: "DD-MM-YYYY, HH:MM"  or  "DD-MM-YYYY HH:MM"  or  "DD-MM-YYYY"
            for fmt in ("%d-%m-%Y, %H:%M", "%d-%m-%Y %H:%M",
                        "%d-%m-%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
                try:
                    return pd.to_datetime(s, format=fmt)
                except Exception:
                    pass
            try:
                return pd.to_datetime(s, dayfirst=True)
            except Exception:
                return pd.NaT

        combined["Installation Date"] = combined["Installation Date & Time"]             .apply(_parse_inst_date).dt.normalize()

        def _gap(d):
            if pd.isna(d): return None
            return (today - d).days

        def _days_band(g):
            if g is None: return "Unknown"
            if g <= 5:   return "0-5 days"
            if g <= 30:  return "6-30 days"
            if g <= 60:  return "31-60 days"
            if g <= 90:  return "61-90 days"
            return "90+ days"

        combined["Gap"]  = combined["Installation Date"].apply(_gap)
        combined["Days"] = combined["Gap"].apply(_days_band)
        _log(f"  ✔  Aging columns added")

        # ── 5. VLOOKUP  →  keep #N/A only ─────────────────────────────────
        _log("━" * 52)
        _log("STEP 5  VLOOKUP against Communication Ever…")
        _log("        Keeping only meters NOT FOUND  (#N/A)")
        _progress(0.80, "VLOOKUP…")

        found_mask  =  combined["Meter ID"].isin(ce_ids)
        found_count = int(found_mask.sum())
        na_df       = combined[~found_mask].copy().reset_index(drop=True)

        _log(f"  Found in Comm Ever       : {found_count:,}")
        _log(f"  NOT found  (#N/A)        : {len(na_df):,}   ← goes into report")
        _progress(0.87, f"#N/A: {len(na_df):,}")

        # ── 6. Split by Communication Type ────────────────────────────────
        _log("━" * 52)
        _log("STEP 6  Splitting by Communication Type…")
        _progress(0.92, "Splitting GPRS / RF…")

        ct_up    = na_df["Communication Type"].astype(str).str.strip().str.upper()
        gprs_df  = na_df[ct_up == "GPRS"].reset_index(drop=True)
        rf_df    = na_df[ct_up == "RF"].reset_index(drop=True)
        other_df = na_df[~ct_up.isin(["GPRS", "RF"])].reset_index(drop=True)

        _log(f"  GPRS  : {len(gprs_df):,}")
        _log(f"  RF    : {len(rf_df):,}")
        if len(other_df):
            _log(f"  Other : {len(other_df):,}  "
                 f"({other_df['Communication Type'].unique().tolist()})")

        # per-source stats
        wc_na   = int((na_df["_src"] == "WC").sum())
        dt_na   = int((na_df["_src"] == "DT").sum())
        wc_gprs = int(((na_df["_src"] == "WC") & (ct_up == "GPRS")).sum())
        wc_rf   = int(((na_df["_src"] == "WC") & (ct_up == "RF")).sum())
        dt_gprs = int(((na_df["_src"] == "DT") & (ct_up == "GPRS")).sum())
        dt_rf   = int(((na_df["_src"] == "DT") & (ct_up == "RF")).sum())

        _EXTRA_COLS = ["Consumer Number (KNO)", "Circle Name",
                       "Division Name", "Sub-Division Name", "Account Number"]

        _state["results"] = {
            "na_df":    na_df[["Meter ID", "Communication Type", "_src",
                                "Installation Date", "Gap", "Days",
                                "Latitude", "Longitude"] + _EXTRA_COLS],
            "gprs_df":  gprs_df[["Meter ID", "Communication Type",
                                  "Installation Date", "Gap", "Days",
                                  "Latitude", "Longitude"] + _EXTRA_COLS],
            "rf_df":    rf_df[["Meter ID", "Communication Type",
                                "Installation Date", "Gap", "Days",
                                "Latitude", "Longitude"] + _EXTRA_COLS],
            "stats": dict(
                wc_total=len(wc_clean), dt_total=len(dt_clean),
                combined=len(combined), found=found_count,
                never=len(na_df), gprs=len(gprs_df), rf=len(rf_df),
                wc_na=wc_na, dt_na=dt_na,
                wc_gprs=wc_gprs, wc_rf=wc_rf,
                dt_gprs=dt_gprs, dt_rf=dt_rf,
            ),
        }

        # update stat cards
        s = _state["results"]["stats"]
        _set_stat("stat_total", f"{s['never']:,}")
        _set_stat("stat_gprs",  f"{s['gprs']:,}")
        _set_stat("stat_rf",    f"{s['rf']:,}")
        _set_stat("stat_wc",    f"{s['wc_na']:,}")
        _set_stat("stat_dt",    f"{s['dt_na']:,}")

        _progress(1.0, f"Done  —  {len(na_df):,} never-communicated meters")
        _log("━" * 52)
        _log(f"✅  Complete!  {len(na_df):,} never-communicated meters found")
        _log(f"   WC source : {wc_na:,}  (GPRS {wc_gprs:,}  RF {wc_rf:,})")
        _log(f"   DT source : {dt_na:,}  (GPRS {dt_gprs:,}  RF {dt_rf:,})")
        _log("   Click  ▶  Download Report  to save the Excel workbook.")
        dpg.configure_item("btn_dl", enabled=True)

    except Exception as e:
        _log(f"ERROR: {e}\n{traceback.format_exc()}")
        _progress(0.0, f"Error: {e}", ok=False)
    finally:
        dpg.configure_item("btn_run", enabled=True, label="  ▶  Run Analysis")


# =============================================================================
#  MODULE 1  —  EXCEL EXPORT
# =============================================================================
def download_report():
    if not _state["results"]:
        _log("No results yet — run analysis first."); return

    dpg.configure_item("btn_dl", enabled=False, label="  Saving…")
    _progress(0.05, "Preparing Excel…")

    try:
        import xlsxwriter

        ts  = datetime.now().strftime("%Y%m%d_%H%M%S")
        out = os.path.join(_get_out_dir(), f"Never_Communicated_Report_{ts}.xlsx")

        na_df   = _state["results"]["na_df"]
        gprs_df = _state["results"]["gprs_df"]
        rf_df   = _state["results"]["rf_df"]
        stats   = _state["results"]["stats"]

        wb = xlsxwriter.Workbook(out, {"constant_memory": True})

        # ── format cache (xlsxwriter formats are reused objects) ──────────
        def _fmt(**kw):
            base = dict(
                font_name="Calibri", font_size=10,
                border=1, border_color="CBD5E0",
                valign="vcenter", align="center",
            )
            base.update(kw)
            return wb.add_format(base)

        HDR   = _fmt(bg_color="1A2744", font_color="FFFFFF", bold=True)
        WHITE = _fmt(bg_color="FFFFFF")
        ALT   = _fmt(bg_color="F0F4FA")
        GPRS  = _fmt(bg_color="DBEAFE")
        RF    = _fmt(bg_color="DCFCE7")
        WC_F  = _fmt(bg_color="FEF9C3")
        DT_F  = _fmt(bg_color="FCE7F3")
        WARN  = _fmt(bg_color="FED7AA", bold=True)
        BOLD  = _fmt(bg_color="FFFFFF", bold=True)
        LEFT  = _fmt(bg_color="FFFFFF", align="left")
        BOLD_L= _fmt(bg_color="FFFFFF", bold=True, align="left")
        SEC   = _fmt(bg_color="1A2744", font_color="FFFFFF", bold=True, align="center")

        # ── helper: write header row + set col widths ─────────────────────
        def _hdr(ws, cols, widths):
            for ci, (col, w) in enumerate(zip(cols, widths)):
                ws.write(0, ci, col, HDR)
                ws.set_column(ci, ci, w)
            ws.freeze_panes(1, 0)
            ws.set_row(0, 20)

        # ── helper: format a date value ───────────────────────────────────
        def _dstr(d):
            if pd.isna(d) or d is None: return ""
            try: return d.strftime("%d-%m-%Y")
            except Exception: return ""

        # ── helper: format a gap value ────────────────────────────────────
        def _gstr(g):
            if g is None or (isinstance(g, float) and pd.isna(g)) or g == "":
                return ""
            try: return str(int(g))
            except Exception: return ""

        # ── Sheet 1 — Never Communicated ──────────────────────────────────
        _progress(0.15, "Sheet 1: Never Communicated…")
        ws1 = wb.add_worksheet("Never Communicated")
        _hdr(ws1,
             ["Meter ID", "Communication Type", "Source",
              "Installation Date", "Gap", "Days",
              "Latitude", "Longitude",
              "Consumer Number (KNO)", "Circle Name",
              "Division Name", "Sub-Division Name", "Account Number"],
             [20, 22, 10, 20, 10, 14, 16, 16, 22, 18, 20, 22, 18])

        # na_df columns (positional): 0=Meter ID, 1=Comm Type, 2=_src,
        #  3=Install Date, 4=Gap, 5=Days, 6=Latitude, 7=Longitude,
        #  8=Consumer Number(KNO), 9=Circle Name, 10=Division Name,
        #  11=Sub-Division Name, 12=Account Number
        na_vals = []
        na_fmts = []
        for ri, row in enumerate(na_df.itertuples(index=False)):
            ct = str(row[1]).strip().upper()
            f  = GPRS if ct == "GPRS" else (RF if ct == "RF" else (ALT if ri % 2 == 1 else WHITE))
            na_vals.append([
                str(row[0]),
                str(row[1]),
                str(row[2]),
                _dstr(row[3]),
                _gstr(row[4]),
                str(row[5]),
                str(row[6] or ""),
                str(row[7] or ""),
                str(row[8] or ""),
                str(row[9] or ""),
                str(row[10] or ""),
                str(row[11] or ""),
                str(row[12] or ""),
            ])
            na_fmts.append(f)

        for ri, (vals, f) in enumerate(zip(na_vals, na_fmts)):
            ws1.set_row(ri + 1, 16)
            for ci, v in enumerate(vals):
                ws1.write(ri + 1, ci, v, f)

        _log(f"  ✔  Sheet 1 written: {len(na_vals):,} rows")

        # ── Sheet 2 — GPRS ────────────────────────────────────────────────
        _progress(0.40, "Sheet 2: GPRS…")
        ws2 = wb.add_worksheet("GPRS")
        _hdr(ws2,
             ["Meter ID", "Communication Type",
              "Installation Date", "Gap", "Days",
              "Latitude", "Longitude",
              "Consumer Number (KNO)", "Circle Name",
              "Division Name", "Sub-Division Name", "Account Number"],
             [20, 22, 20, 10, 14, 16, 16, 22, 18, 20, 22, 18])

        for ri, row in enumerate(gprs_df.itertuples(index=False)):
            f = GPRS if ri % 2 == 0 else ALT
            ws2.set_row(ri + 1, 16)
            # gprs_df cols: 0=Meter ID, 1=Comm Type, 2=Install Date, 3=Gap,
            #  4=Days, 5=Lat, 6=Lon, 7=KNO, 8=Circle, 9=Div, 10=SubDiv, 11=Acct
            vals = [
                str(row[0]),
                str(row[1]),
                _dstr(row[2]),
                _gstr(row[3]),
                str(row[4]),
                str(row[5] or ""),
                str(row[6] or ""),
                str(row[7] or ""),
                str(row[8] or ""),
                str(row[9] or ""),
                str(row[10] or ""),
                str(row[11] or ""),
            ]
            for ci, v in enumerate(vals):
                ws2.write(ri + 1, ci, v, f)

        _log(f"  ✔  Sheet 2 written: {len(gprs_df):,} rows")

        # ── Sheet 3 — RF ──────────────────────────────────────────────────
        _progress(0.60, "Sheet 3: RF…")
        ws3 = wb.add_worksheet("RF")
        _hdr(ws3,
             ["Meter ID", "Communication Type",
              "Installation Date", "Gap", "Days",
              "Latitude", "Longitude",
              "Consumer Number (KNO)", "Circle Name",
              "Division Name", "Sub-Division Name", "Account Number"],
             [20, 22, 20, 10, 14, 16, 16, 22, 18, 20, 22, 18])

        for ri, row in enumerate(rf_df.itertuples(index=False)):
            f = RF if ri % 2 == 0 else ALT
            ws3.set_row(ri + 1, 16)
            # rf_df cols: 0=Meter ID, 1=Comm Type, 2=Install Date, 3=Gap,
            #  4=Days, 5=Lat, 6=Lon, 7=KNO, 8=Circle, 9=Div, 10=SubDiv, 11=Acct
            vals = [
                str(row[0]),
                str(row[1]),
                _dstr(row[2]),
                _gstr(row[3]),
                str(row[4]),
                str(row[5] or ""),
                str(row[6] or ""),
                str(row[7] or ""),
                str(row[8] or ""),
                str(row[9] or ""),
                str(row[10] or ""),
                str(row[11] or ""),
            ]
            for ci, v in enumerate(vals):
                ws3.write(ri + 1, ci, v, f)

        _log(f"  ✔  Sheet 3 written: {len(rf_df):,} rows")

        # ── Sheet 4 — Summary ─────────────────────────────────────────────
        _progress(0.80, "Sheet 4: Summary…")
        ws4 = wb.add_worksheet("Summary")
        ws4.set_column(0, 0, 44)
        ws4.set_column(1, 1, 18)

        _r4 = [0]   # mutable row counter

        def sec_hdr(label):
            r = _r4[0]
            ws4.merge_range(r, 0, r, 1, label, SEC)
            ws4.set_row(r, 18)
            _r4[0] += 1

        def sec_row(label, val, fmt_l=LEFT, fmt_v=WHITE, bold=False):
            r = _r4[0]
            ws4.write(r, 0, label, BOLD_L if bold else fmt_l)
            ws4.write(r, 1, val,   BOLD   if bold else fmt_v)
            ws4.set_row(r, 16)
            _r4[0] += 1

        def blank_row():
            r = _r4[0]
            ws4.write(r, 0, "", WHITE); ws4.write(r, 1, "", WHITE)
            _r4[0] += 1

        sec_hdr("NON NEVER UN BOT  —  Module 1 Summary Report")
        sec_row("Report Generated",
                datetime.now().strftime("%d %b %Y  %H:%M:%S"))
        sec_row("WC File",  os.path.basename(_state["wc_path"] or "—"))
        sec_row("DT File",  os.path.basename(_state["dt_path"] or "—"))
        sec_row("Comm Ever File",
                os.path.basename(_state["ce_path"] or "—"))
        blank_row()

        sec_hdr("INPUT FILE COUNTS")
        sec_row("WC Consumer Installation — total rows", stats["wc_total"])
        sec_row("DT Meter Installation — total rows",    stats["dt_total"])
        sec_row("Combined after deduplication",          stats["combined"], bold=True)
        sec_row("Communication Ever — lookup size",
                stats["found"] + stats["never"])
        blank_row()

        sec_hdr("VLOOKUP RESULT")
        sec_row("Meters FOUND in Comm Ever",           stats["found"])
        sec_row("Meters NOT FOUND  (#N/A)  ← report", stats["never"],
                fmt_l=_fmt(bg_color="FED7AA", bold=True, align="left"),
                fmt_v=WARN, bold=False)
        blank_row()

        sec_hdr("BREAKDOWN BY SOURCE")
        sec_row("WC — Never Communicated total",   stats["wc_na"],
                fmt_l=_fmt(bg_color="FEF9C3", align="left"),
                fmt_v=_fmt(bg_color="FEF9C3"))
        sec_row("  WC — GPRS",  stats["wc_gprs"])
        sec_row("  WC — RF",    stats["wc_rf"])
        sec_row("DT — Never Communicated total",   stats["dt_na"],
                fmt_l=_fmt(bg_color="FCE7F3", align="left"),
                fmt_v=_fmt(bg_color="FCE7F3"))
        sec_row("  DT — GPRS",  stats["dt_gprs"])
        sec_row("  DT — RF",    stats["dt_rf"])
        blank_row()

        sec_hdr("BREAKDOWN BY COMMUNICATION TYPE")
        sec_row("GPRS — Never Communicated", stats["gprs"],
                fmt_l=_fmt(bg_color="DBEAFE", align="left"),
                fmt_v=_fmt(bg_color="DBEAFE"))
        sec_row("RF   — Never Communicated", stats["rf"],
                fmt_l=_fmt(bg_color="DCFCE7", align="left"),
                fmt_v=_fmt(bg_color="DCFCE7"))
        other = stats["never"] - stats["gprs"] - stats["rf"]
        if other: sec_row("Other comm types", other)
        blank_row()

        sec_hdr("COLOUR LEGEND  (Never Communicated sheet)")
        sec_row("Light Blue  — GPRS meter",  "",
                fmt_l=_fmt(bg_color="DBEAFE", align="left"),
                fmt_v=_fmt(bg_color="DBEAFE"))
        sec_row("Light Green — RF meter",    "",
                fmt_l=_fmt(bg_color="DCFCE7", align="left"),
                fmt_v=_fmt(bg_color="DCFCE7"))

        _progress(0.95, "Saving…")
        wb.close()          # xlsxwriter writes the file on close()

        _progress(1.0, f"Saved: {os.path.basename(out)}")
        _log(f"\n💾  Report saved →\n   {out}")
        _log(f"\n   Sheets: "
             f"Never Communicated ({stats['never']:,})  |  "
             f"GPRS ({stats['gprs']:,})  |  "
             f"RF ({stats['rf']:,})  |  Summary")

    except Exception as e:
        _log(f"Save error: {e}\n{traceback.format_exc()}")
        _progress(0.0, f"Error: {e}", ok=False)
    finally:
        dpg.configure_item("btn_dl", enabled=True, label="  ⬇  Download Report")



# =============================================================================
#  MODULE 2  —  ANALYSIS
# =============================================================================
def run_m2_analysis():
    dpg.configure_item("btn_m2_run", enabled=False, label="  Processing…")
    dpg.configure_item("btn_m2_dl",  enabled=False)
    dpg.set_value("log_m2_box", "")
    _m2_progress(0.0, "Starting…")

    try:
        nc_path  = _state["m2_nc_path"]
        nms_path = _state["m2_nms_path"]
        rf_path  = _state["m2_rf_path"]

        missing = [n for n, p in [
            ("HES — Non-Com-Ever file",      nc_path),
            ("NMS — Meter(in)/Nodes file",   nms_path),
            ("Module 1 RF sheet (xlsx)",     rf_path),
        ] if not p]
        if missing:
            _m2_log("⚠  Please browse the following files first:")
            for m in missing: _m2_log(f"   • {m}")
            _m2_progress(0.0, "Files missing", ok=False)
            return

        # ── helper: load one sheet from xlsx ─────────────────────────────
        def _load_sheet_extra(path, sheet_name):
            """Returns (id_set, extra_dict) reading Meter ID + columns from sheet."""
            import openpyxl as _opx
            _wb = _opx.load_workbook(path, read_only=True, data_only=True)
            _ws = _wb[sheet_name] if sheet_name in _wb.sheetnames else None
            if _ws is None:
                _wb.close()
                return set(), {}
            _ri  = _ws.iter_rows(values_only=True)
            _hdr = [str(c).strip() if c is not None else "" for c in next(_ri)]
            _lm  = {h.lower(): i for i, h in enumerate(_hdr)}
            _want = ["Meter ID", "Communication Type", "Installation Date",
                     "Gap", "Days", "Latitude", "Longitude",
                     "Consumer Number (KNO)", "Circle Name",
                     "Division Name", "Sub-Division Name", "Account Number"]
            _fi  = {k: _lm.get(k.lower()) for k in _want}
            _mid_i = _fi["Meter ID"]
            ids_set, extra = set(), {}
            for _row in _ri:
                _mid_v = (str(_row[_mid_i]).strip()
                          if _mid_i is not None and _row[_mid_i] is not None
                          else "")
                if _mid_v:
                    ids_set.add(_mid_v)
                    extra[_mid_v] = {
                        k: (str(_row[_fi[k]]).strip()
                            if _fi.get(k) is not None and _row[_fi[k]] is not None
                            else "")
                        for k in _want if k != "Meter ID"
                    }
            _wb.close()
            return ids_set, extra

        # ── STEP 1  Load Module 1 RF + GPRS Meter IDs ─────────────────────
        _m2_log("━" * 52)
        _m2_log("STEP 1  Loading Module 1 RF + GPRS sheets…")
        _m2_progress(0.05, "Loading RF + GPRS sheets…")

        ext = os.path.splitext(rf_path)[1].lower()
        if ext in (".xlsx", ".xls"):
            rf_ids,   rf_extra   = _load_sheet_extra(rf_path, "RF")
            gprs_ids, gprs_extra = _load_sheet_extra(rf_path, "GPRS")
        else:
            _csv_df = pd.read_csv(rf_path, dtype=str, low_memory=False)
            _csv_df.columns = [c.strip() for c in _csv_df.columns]
            _mid_col = _find_col(_csv_df, ["Meter ID", "MeterID", "meter_id"])
            rf_ids   = set(_csv_df[_mid_col].astype(str).str.strip()) if _mid_col else set()
            rf_extra = {}
            gprs_ids, gprs_extra = set(), {}

        _m2_log(f"  ✔  RF   meter IDs : {len(rf_ids):,}")
        _m2_log(f"  ✔  GPRS meter IDs : {len(gprs_ids):,}")
        _m2_progress(0.14, f"RF {len(rf_ids):,}  |  GPRS {len(gprs_ids):,}")

        # ── STEP 2  Load Non-Com-Ever  (HES) ──────────────────────────────
        _m2_log("━" * 52)
        _m2_log("STEP 2  Loading Non-Com-Ever  (HES)…")
        _m2_progress(0.20, "Loading Non-Com-Ever…")

        nc_df = _read(nc_path)
        nc_df.columns = [c.strip() for c in nc_df.columns]

        nc_mid = _find_col(nc_df, ["Meter ID", "MeterID", "meter_id", "Meter No"])
        nc_act = _find_col(nc_df, ["Activation Status", "ActivationStatus",
                                    "activation_status"])
        if not nc_mid or not nc_act:
            _m2_log(f"  ERROR — required columns not found in Non-Com-Ever file.")
            _m2_log(f"  Need: 'Meter ID', 'Activation Status'")
            _m2_log(f"  Found: {list(nc_df.columns)[:10]}")
            _m2_progress(0.0, "Column error", ok=False); return

        nc_df["_mid_str"] = nc_df[nc_mid].astype(str).str.strip()
        _m2_log(f"  ✔  {len(nc_df):,} rows  |  "
                f"Activation Status values: "
                f"{nc_df[nc_act].astype(str).str.strip().str.lower().unique().tolist()}")

        # ── STEP 3  Enrich ALL RF meters with Activation Status from Non-Com ──
        _m2_log("━" * 52)
        _m2_log("STEP 3  RF — enriching all Module 1 RF meters with Activation Status…")
        _m2_progress(0.28, "Enriching RF with Activation Status…")

        # Build lookup: Meter ID → Activation Status from Non-Com-Ever
        nc_act_lookup = nc_df.set_index("_mid_str")[nc_act].to_dict()

        def _clean_act(v):
            s = str(v).strip()
            return "" if s.lower() in ("nan", "none", "") else s

        # Start from ALL rf_extra keys (all Module 1 RF meters)
        rf_base_ids = list(rf_ids)
        nc_rf_matched_ids = rf_ids & set(nc_act_lookup.keys())
        nc_rf_unmatched   = rf_ids - set(nc_act_lookup.keys())

        act_rf_vals    = [_clean_act(nc_act_lookup.get(mid, "")).lower() for mid in rf_base_ids]
        rf_true_count  = sum(1 for v in act_rf_vals if v == "true")
        rf_false_count = sum(1 for v in act_rf_vals if v == "false")
        rf_nan_count   = sum(1 for v in act_rf_vals if v == "")

        _m2_log(f"  Total RF meters (Module 1)     : {len(rf_ids):,}")
        _m2_log(f"  Found in Non-Com-Ever          : {len(nc_rf_matched_ids):,}")
        _m2_log(f"  Not in Non-Com-Ever (blank)    : {len(nc_rf_unmatched):,}")
        _m2_log(f"  Activation = True              : {rf_true_count:,}")
        _m2_log(f"  Activation = False             : {rf_false_count:,}")
        _m2_log(f"  Activation = blank             : {rf_nan_count:,}")
        _m2_progress(0.38, f"RF enriched: {len(rf_ids):,}")

        # ── STEP 4  Enrich ALL GPRS meters with Activation Status from Non-Com ─
        _m2_log("━" * 52)
        _m2_log("STEP 4  GPRS — enriching all Module 1 GPRS meters with Activation Status…")
        _m2_log("        (No NMS step for GPRS)")
        _m2_progress(0.44, "Enriching GPRS with Activation Status…")

        gprs_base_ids        = list(gprs_ids)
        nc_gprs_matched_ids  = gprs_ids & set(nc_act_lookup.keys())
        nc_gprs_unmatched    = gprs_ids - set(nc_act_lookup.keys())

        act_gprs_vals    = [_clean_act(nc_act_lookup.get(mid, "")).lower() for mid in gprs_base_ids]
        gprs_true_count  = sum(1 for v in act_gprs_vals if v == "true")
        gprs_false_count = sum(1 for v in act_gprs_vals if v == "false")
        gprs_nan_count   = sum(1 for v in act_gprs_vals if v == "")

        _m2_log(f"  Total GPRS meters (Module 1)   : {len(gprs_ids):,}")
        _m2_log(f"  Found in Non-Com-Ever          : {len(nc_gprs_matched_ids):,}")
        _m2_log(f"  Not in Non-Com-Ever (blank)    : {len(nc_gprs_unmatched):,}")
        _m2_log(f"  Activation = True              : {gprs_true_count:,}")
        _m2_log(f"  Activation = False             : {gprs_false_count:,}")
        _m2_log(f"  Activation = blank             : {gprs_nan_count:,}")
        _m2_progress(0.52, f"GPRS enriched: {len(gprs_ids):,}")

        # ── STEP 5  Load NMS — Meter(in) / Nodes  (for RF only) ───────────
        _m2_log("━" * 52)
        _m2_log("STEP 5  Loading NMS — Meter(in) / Nodes file  (RF only)…")
        _m2_progress(0.58, "Loading NMS…")

        nms_df = _read(nms_path)
        nms_df.columns = [c.strip() for c in nms_df.columns]

        nms_did = _find_col(nms_df, ["Device Id", "Device ID", "device_id",
                                      "DeviceId", "deviceid"])
        if not nms_did:
            _m2_log(f"  ERROR — 'Device Id' column not found in NMS file.")
            _m2_log(f"  Found: {list(nms_df.columns)[:10]}")
            _m2_progress(0.0, "Column error", ok=False); return

        _m2_log(f"  ✔  {len(nms_df):,} rows loaded from NMS")
        _m2_progress(0.65, f"NMS loaded: {len(nms_df):,}")

        # ── STEP 6  VLOOKUP ALL RF meters vs NMS  (Meter ID == Device Id) ──
        _m2_log("━" * 52)
        _m2_log("STEP 6  RF — VLOOKUP all RF Meter IDs vs NMS Device Id…")
        _m2_progress(0.70, "VLOOKUP RF vs NMS…")

        nms_df["_did_str"] = (nms_df[nms_did].astype(str).str.strip()
                                              .str.split(".").str[0])

        nms_status_col = _find_col(nms_df, ["nodestatus", "node status",
                                             "NodeStatus", "status"])
        nms_time_col   = _find_col(nms_df, ["Last Update time", "LastUpdateTime",
                                             "last_update_time"])
        if nms_status_col:
            nms_df["_status_rank"] = (nms_df[nms_status_col]
                                      .astype(str).str.strip().str.lower()
                                      .map(lambda s: 0 if "logged in" in s else 1))
        else:
            nms_df["_status_rank"] = 0

        sort_cols = ["_did_str", "_status_rank"]
        if nms_time_col:
            sort_cols.append(nms_time_col)

        nms_df = (nms_df.sort_values(sort_cols,
                                     ascending=[True, True, False]
                                     if nms_time_col else [True, True])
                        .drop_duplicates(subset=["_did_str"], keep="first")
                        .reset_index(drop=True))

        _m2_log(f"  NMS after dedup : {len(nms_df):,} unique Device IDs")

        nms_cols_extra = [c for c in nms_df.columns
                          if c not in (nms_did, "_did_str", "_status_rank")]
        nms_lookup = nms_df.set_index("_did_str")[nms_cols_extra].to_dict("index")

        nms_matched   = sum(1 for mid in rf_ids if mid in nms_lookup)
        nms_unmatched = len(rf_ids) - nms_matched
        _m2_log(f"  RF meters found in NMS    : {nms_matched:,}")
        _m2_log(f"  RF meters not in NMS      : {nms_unmatched:,}")
        _m2_progress(0.82, f"NMS matched: {nms_matched:,}")

        # ── Build RF output  — ALL Module 1 RF meters (vectorised) ───────
        RF_COLS = ["Meter ID", "Communication Type", "Installation Date",
                   "Gap", "Days", "Activation Status", "In NMS",
                   "Latitude", "Longitude",
                   "Consumer Number (KNO)", "Circle Name",
                   "Division Name", "Sub-Division Name", "Account Number"]

        # Convert rf_extra dict → DataFrame for fast merge
        rf_extra_df = pd.DataFrame.from_dict(rf_extra, orient="index",
                          columns=["Communication Type", "Installation Date",
                                   "Gap", "Days",
                                   "Latitude", "Longitude",
                                   "Consumer Number (KNO)", "Circle Name",
                                   "Division Name", "Sub-Division Name",
                                   "Account Number"]).reset_index()
        rf_extra_df.rename(columns={"index": "Meter ID"}, inplace=True)

        # Activation Status lookup Series
        act_lookup_s = pd.Series(nc_act_lookup)

        rf_all_df = rf_extra_df.copy()
        rf_all_df["Activation Status"] = rf_all_df["Meter ID"].map(act_lookup_s).fillna("").apply(
            lambda v: "" if str(v).strip().lower() in ("nan", "none", "", "true") else str(v).strip()
        )
        nms_set = set(nms_lookup.keys())
        rf_all_df["In NMS"] = rf_all_df["Meter ID"].apply(
            lambda m: "Yes" if m in nms_set else "No"
        )
        rf_all_df = rf_all_df[RF_COLS].reset_index(drop=True)

        rf_found_df    = rf_all_df[rf_all_df["In NMS"] == "Yes"].reset_index(drop=True)
        rf_notfound_df = rf_all_df[rf_all_df["In NMS"] == "No"].reset_index(drop=True)

        # ── Build GPRS output  — ALL Module 1 GPRS meters (vectorised) ───
        GPRS_COLS = ["Meter ID", "Communication Type", "Installation Date",
                     "Gap", "Days", "Activation Status",
                     "Latitude", "Longitude",
                     "Consumer Number (KNO)", "Circle Name",
                     "Division Name", "Sub-Division Name", "Account Number"]

        gprs_extra_df = pd.DataFrame.from_dict(gprs_extra, orient="index",
                            columns=["Communication Type", "Installation Date",
                                     "Gap", "Days",
                                     "Latitude", "Longitude",
                                     "Consumer Number (KNO)", "Circle Name",
                                     "Division Name", "Sub-Division Name",
                                     "Account Number"]).reset_index()
        gprs_extra_df.rename(columns={"index": "Meter ID"}, inplace=True)

        gprs_false_df = gprs_extra_df.copy()
        gprs_false_df["Activation Status"] = gprs_false_df["Meter ID"].map(act_lookup_s).fillna("").apply(
            lambda v: "" if str(v).strip().lower() in ("nan", "none", "", "true") else str(v).strip()
        )
        gprs_false_df = gprs_false_df[GPRS_COLS].reset_index(drop=True)

        # ── Store results ─────────────────────────────────────────────────
        _state["m2_results"] = {
            "rf_all_df":      rf_all_df,
            "rf_found_df":    rf_found_df,
            "rf_notfound_df": rf_notfound_df,
            "gprs_false_df":  gprs_false_df,
            "stats": dict(
                rf_total            = len(rf_ids),
                gprs_total          = len(gprs_ids),
                nc_total            = len(nc_df),
                nc_rf_matched       = len(nc_rf_matched_ids),
                nc_rf_unmatched     = len(nc_rf_unmatched),
                nc_gprs_matched     = len(nc_gprs_matched_ids),
                nc_gprs_unmatched   = len(nc_gprs_unmatched),
                rf_report           = len(rf_all_df),
                rf_true             = rf_true_count,
                rf_false            = rf_false_count,
                rf_nan              = rf_nan_count,
                gprs_report         = len(gprs_false_df),
                gprs_true           = gprs_true_count,
                gprs_false          = gprs_false_count,
                gprs_nan            = gprs_nan_count,
                nms_total           = len(nms_df),
                nms_matched         = nms_matched,
                nms_unmatched       = nms_unmatched,
            ),
        }

        _m2_set_stat("m2_stat_rf_false",   f"{len(rf_all_df):,}")
        _m2_set_stat("m2_stat_gprs_false", f"{len(gprs_false_df):,}")
        _m2_set_stat("m2_stat_nms",        f"{nms_matched:,}")

        _m2_progress(1.0,
            f"Done  —  RF: {len(rf_all_df):,}  |  GPRS: {len(gprs_false_df):,}")
        _m2_log("━" * 52)
        _m2_log(f"✅  Complete!")
        _m2_log(f"   RF   : {len(rf_all_df):,} total  "
                f"(Act. found: {len(nc_rf_matched_ids):,}  |  blank: {len(nc_rf_unmatched):,}  |  NMS: {nms_matched:,})")
        _m2_log(f"   GPRS : {len(gprs_false_df):,} total  "
                f"(Act. found: {len(nc_gprs_matched_ids):,}  |  blank: {len(nc_gprs_unmatched):,})")
        _m2_log("   Click  ▶  Download Report  to save the Excel workbook.")
        dpg.configure_item("btn_m2_dl", enabled=True)

    except Exception as e:
        _m2_log(f"ERROR: {e}\n{traceback.format_exc()}")
        _m2_progress(0.0, f"Error: {e}", ok=False)
    finally:
        dpg.configure_item("btn_m2_run", enabled=True, label="  ▶  Run Analysis")

# =============================================================================
#  MODULE 2  —  HELPERS  (separate log / progress so they don't clash with M1)
# =============================================================================
def _m2_log(msg: str):
    try:
        prev = dpg.get_value("log_m2_box")
        dpg.set_value("log_m2_box", prev + msg + "\n")
        dpg.set_y_scroll("log_m2_scroll", dpg.get_y_scroll_max("log_m2_scroll"))
    except Exception:
        pass

def _m2_progress(v: float, msg: str = "", ok: bool = True):
    try:
        dpg.set_value("prog_m2_bar", v)
        dpg.configure_item("prog_m2_bar", overlay=f"{int(v*100)}%  {msg}")
        col = GREEN if v >= 1.0 else (RED if not ok else AMBER)
        dpg.set_value("prog_m2_lbl", f"  {msg}")
        dpg.configure_item("prog_m2_lbl", color=col)
    except Exception:
        pass

def _m2_set_stat(tag, val):
    try: dpg.set_value(tag, str(val))
    except Exception: pass


# =============================================================================
#  MODULE 2  —  EXCEL EXPORT
# =============================================================================
def download_m2_report():
    if not _state["m2_results"]:
        _m2_log("No results yet — run analysis first."); return

    dpg.configure_item("btn_m2_dl", enabled=False, label="  Saving…")
    _m2_progress(0.05, "Preparing Excel…")

    try:
        import xlsxwriter

        ts            = datetime.now().strftime("%Y%m%d_%H%M%S")
        out           = os.path.join(_get_out_dir(),
                                     f"NonCom_RF_GPRS_Report_{ts}.xlsx")
        rf_all_df     = _state["m2_results"]["rf_all_df"]
        gprs_false_df = _state["m2_results"]["gprs_false_df"]
        stats         = _state["m2_results"]["stats"]

        wb = xlsxwriter.Workbook(out, {"constant_memory": True})

        # ── format cache ──────────────────────────────────────────────────
        def _fmt(**kw):
            base = dict(
                font_name="Calibri", font_size=10,
                border=1, border_color="CBD5E0",
                valign="vcenter", align="center",
            )
            base.update(kw)
            return wb.add_format(base)

        HDR     = _fmt(bg_color="1A2744", font_color="FFFFFF", bold=True)
        WHITE   = _fmt(bg_color="FFFFFF")
        ALT     = _fmt(bg_color="F0F4FA")
        FOUND_F = _fmt(bg_color="DCFCE7")   # green  — in NMS
        MISS_F  = _fmt(bg_color="FEE2E2")   # red    — not in NMS
        GPRS_F  = _fmt(bg_color="DBEAFE")   # blue   — GPRS rows
        LEFT    = _fmt(bg_color="FFFFFF", align="left")
        BOLD_L  = _fmt(bg_color="FFFFFF", bold=True, align="left")
        BOLD    = _fmt(bg_color="FFFFFF", bold=True)
        SEC     = _fmt(bg_color="1A2744", font_color="FFFFFF", bold=True, align="center")
        FOUND_L = _fmt(bg_color="DCFCE7", align="left")
        MISS_L  = _fmt(bg_color="FEE2E2", align="left")
        GPRS_L  = _fmt(bg_color="DBEAFE", align="left")

        RF_COLS   = ["Meter ID", "Communication Type", "Installation Date",
                     "Gap", "Days", "Activation Status", "In NMS",
                     "Latitude", "Longitude",
                     "Consumer Number (KNO)", "Circle Name",
                     "Division Name", "Sub-Division Name", "Account Number"]
        RF_WIDTHS = [20, 22, 18, 8, 14, 20, 10, 16, 16, 22, 18, 20, 22, 18]

        GPRS_COLS   = ["Meter ID", "Communication Type", "Installation Date",
                       "Gap", "Days", "Activation Status",
                       "Latitude", "Longitude",
                       "Consumer Number (KNO)", "Circle Name",
                       "Division Name", "Sub-Division Name", "Account Number"]
        GPRS_WIDTHS = [20, 22, 18, 8, 14, 20, 16, 16, 22, 18, 20, 22, 18]

        def _hdr(ws, cols, widths):
            for ci, (col, w) in enumerate(zip(cols, widths)):
                ws.write(0, ci, col, HDR)
                ws.set_column(ci, ci, w)
            ws.freeze_panes(1, 0)
            ws.set_row(0, 20)

        def _cell(v):
            """Normalise a cell value — blank out nan/None sentinels."""
            s = str(v) if v not in (None, "", "nan", "None") else ""
            return s

        # ── Sheet 1 — RF ─────────────────────────────────────────────────
        _m2_progress(0.20, "Sheet 1: RF…")
        ws1 = wb.add_worksheet("RF")
        _hdr(ws1, RF_COLS, RF_WIDTHS)

        # rf_all_df columns (positional):
        # 0=Meter ID, 1=Communication Type, 2=Installation Date,
        # 3=Gap, 4=Days, 5=Activation Status, 6=In NMS,
        # 7=Latitude, 8=Longitude,
        # 9=Consumer Number(KNO), 10=Circle Name, 11=Division Name,
        # 12=Sub-Division Name, 13=Account Number
        for ri, row in enumerate(rf_all_df.itertuples(index=False)):
            in_nms = str(row[6]).strip()
            f = FOUND_F if in_nms == "Yes" else (MISS_F if ri % 2 == 0 else ALT)
            ws1.set_row(ri + 1, 15)
            vals = [_cell(row[0]),  _cell(row[1]),  _cell(row[2]),
                    _cell(row[3]),  _cell(row[4]),  _cell(row[5]),
                    _cell(row[6]),  _cell(row[7]),  _cell(row[8]),
                    _cell(row[9]),  _cell(row[10]), _cell(row[11]),
                    _cell(row[12]), _cell(row[13])]
            for ci, v in enumerate(vals):
                ws1.write(ri + 1, ci, v, f)

        _m2_log(f"  ✔  Sheet 1 (RF) written: {len(rf_all_df):,} rows")

        # ── Sheet 2 — GPRS ───────────────────────────────────────────────
        _m2_progress(0.55, "Sheet 2: GPRS…")
        ws2 = wb.add_worksheet("GPRS")
        _hdr(ws2, GPRS_COLS, GPRS_WIDTHS)

        # gprs_false_df columns (positional):
        # 0=Meter ID, 1=Communication Type, 2=Installation Date,
        # 3=Gap, 4=Days, 5=Activation Status, 6=Latitude, 7=Longitude,
        # 8=Consumer Number(KNO), 9=Circle Name, 10=Division Name,
        # 11=Sub-Division Name, 12=Account Number
        for ri, row in enumerate(gprs_false_df.itertuples(index=False)):
            f = GPRS_F if ri % 2 == 0 else ALT
            ws2.set_row(ri + 1, 15)
            vals = [_cell(row[0]),  _cell(row[1]),  _cell(row[2]),
                    _cell(row[3]),  _cell(row[4]),  _cell(row[5]),
                    _cell(row[6]),  _cell(row[7]),
                    _cell(row[8]),  _cell(row[9]),  _cell(row[10]),
                    _cell(row[11]), _cell(row[12])]
            for ci, v in enumerate(vals):
                ws2.write(ri + 1, ci, v, f)

        _m2_log(f"  ✔  Sheet 2 (GPRS) written: {len(gprs_false_df):,} rows")

        # ── Sheet 3 — Summary ─────────────────────────────────────────────
        _m2_progress(0.80, "Sheet 3: Summary…")
        ws3 = wb.add_worksheet("Summary")
        ws3.set_column(0, 0, 46)
        ws3.set_column(1, 1, 18)

        _r3 = [0]

        def shdr(label):
            r = _r3[0]
            ws3.merge_range(r, 0, r, 1, label, SEC)
            ws3.set_row(r, 18)
            _r3[0] += 1

        def srow(label, val, fmt_l=LEFT, fmt_v=WHITE, bold=False):
            r = _r3[0]
            ws3.write(r, 0, label, BOLD_L if bold else fmt_l)
            ws3.write(r, 1, val,   BOLD   if bold else fmt_v)
            ws3.set_row(r, 16)
            _r3[0] += 1

        def blank():
            r = _r3[0]
            ws3.write(r, 0, "", WHITE); ws3.write(r, 1, "", WHITE)
            ws3.set_row(r, 8)
            _r3[0] += 1

        shdr("Module 2  —  Non-Com RF & GPRS Report")
        srow("Report Generated", datetime.now().strftime("%d %b %Y  %H:%M:%S"))
        blank()

        shdr("RF")
        srow("Total RF meters (Module 1)",         stats["rf_total"],        bold=True)
        srow("  Found in Non-Com-Ever",            stats["nc_rf_matched"])
        srow("  Not in Non-Com-Ever (blank)",      stats["nc_rf_unmatched"])
        srow("  Activation = True",                stats["rf_true"])
        srow("  Activation = False",               stats["rf_false"])
        srow("  Activation = Blank",               stats["rf_nan"])
        blank()
        srow("  Found in NMS  (In NMS = Yes)",     stats["nms_matched"],
             fmt_l=FOUND_L, fmt_v=_fmt(bg_color="DCFCE7"))
        srow("  Not found in NMS (In NMS = No)",   stats["nms_unmatched"],
             fmt_l=MISS_L,  fmt_v=_fmt(bg_color="FEE2E2"))
        blank()

        shdr("GPRS")
        srow("Total GPRS meters (Module 1)",       stats["gprs_total"],       bold=True)
        srow("  Found in Non-Com-Ever",            stats["nc_gprs_matched"])
        srow("  Not in Non-Com-Ever (blank)",      stats["nc_gprs_unmatched"])
        srow("  Activation = True",                stats["gprs_true"])
        srow("  Activation = False",               stats["gprs_false"])
        srow("  Activation = Blank",               stats["gprs_nan"])
        blank()

        shdr("COLOUR LEGEND  (RF sheet)")
        srow("Light Green  — RF meter found in NMS",  "", fmt_l=FOUND_L,
             fmt_v=_fmt(bg_color="DCFCE7"))
        srow("Light Red    — RF meter NOT in NMS",     "", fmt_l=MISS_L,
             fmt_v=_fmt(bg_color="FEE2E2"))
        srow("Light Blue   — GPRS row",                "", fmt_l=GPRS_L,
             fmt_v=_fmt(bg_color="DBEAFE"))

        _m2_progress(0.95, "Saving…")
        wb.close()
        _m2_progress(1.0, f"Saved: {os.path.basename(out)}")
        _m2_log(f"\n💾  Report saved →\n   {out}")
        _m2_log(f"\n   Sheets:  RF ({stats['rf_report']:,})"
                f"  |  GPRS ({stats['gprs_report']:,})"
                f"  |  Summary")

    except Exception as e:
        _m2_log(f"Save error: {e}\n{traceback.format_exc()}")
        _m2_progress(0.0, f"Error: {e}", ok=False)
    finally:
        dpg.configure_item("btn_m2_dl", enabled=True, label="  ⬇  Download Report")

# =============================================================================
#  MODULE 3  —  HELPERS
# =============================================================================
def _m3_log(msg: str):
    try:
        prev = dpg.get_value("log_m3_box")
        dpg.set_value("log_m3_box", prev + msg + "\n")
        dpg.set_y_scroll("log_m3_scroll", dpg.get_y_scroll_max("log_m3_scroll"))
    except Exception:
        pass

def _m3_progress(v: float, msg: str = "", ok: bool = True):
    try:
        dpg.set_value("prog_m3_bar", v)
        dpg.configure_item("prog_m3_bar", overlay=f"{int(v*100)}%  {msg}")
        col = GREEN if v >= 1.0 else (RED if not ok else AMBER)
        dpg.set_value("prog_m3_lbl", f"  {msg}")
        dpg.configure_item("prog_m3_lbl", color=col)
    except Exception:
        pass

def _m3_set_stat(tag, val):
    try: dpg.set_value(tag, str(val))
    except Exception: pass


# =============================================================================
#  MODULE 3  —  ANALYSIS
# =============================================================================
def run_m3_analysis():
    dpg.configure_item("btn_m3_run", enabled=False, label="  Processing…")
    dpg.configure_item("btn_m3_dl",  enabled=False)
    dpg.set_value("log_m3_box", "")
    _m3_progress(0.0, "Starting…")

    def _go():
        try:
            m2_path  = _state["m3_m2_path"]
            nic_path = _state["m3_nic_path"]
            onm_path = _state["m3_onm_path"]

            missing = []
            if not m2_path:  missing.append("Module 2 Output xlsx")
            if not nic_path: missing.append("Smart NIC Activity file")
            if not onm_path: missing.append("O&M Activity file")
            if missing:
                _m3_log("⚠  Please browse the following files first:")
                for m in missing: _m3_log(f"   • {m}")
                _m3_progress(0.0, "Files missing", ok=False); return

            # ── STEP 1  Load Module 2 RF + GPRS sheets ────────────────────
            _m3_log("━" * 52)
            _m3_log("STEP 1  Loading Module 2 RF + GPRS sheets…")
            _m3_progress(0.05, "Loading Module 2 output…")

            import openpyxl
            wb = openpyxl.load_workbook(m2_path, read_only=True, data_only=True)
            sheets = wb.sheetnames
            _m3_log(f"  Sheets found: {sheets}")

            def _sheet_to_df(ws):
                rows = list(ws.iter_rows(values_only=True))
                if not rows: return pd.DataFrame()
                hdr = [str(c).strip() if c is not None else "" for c in rows[0]]
                data = [[str(v).strip() if v is not None else "" for v in r]
                        for r in rows[1:]]
                return pd.DataFrame(data, columns=hdr)

            rf_df   = _sheet_to_df(wb["RF"])   if "RF"   in sheets else pd.DataFrame()
            gprs_df = _sheet_to_df(wb["GPRS"]) if "GPRS" in sheets else pd.DataFrame()
            wb.close()

            _m3_log(f"  RF   rows : {len(rf_df):,}")
            _m3_log(f"  GPRS rows : {len(gprs_df):,}")
            _m3_progress(0.15, f"RF {len(rf_df):,}  |  GPRS {len(gprs_df):,}")

            # ── STEP 2  Load Smart NIC Activity file ──────────────────────
            _m3_log("━" * 52)
            _m3_log("STEP 2  Loading Smart NIC Activity file…")
            _m3_progress(0.25, "Loading Smart NIC…")

            ext = os.path.splitext(nic_path)[1].lower()
            if ext in (".xlsx", ".xls"):
                nic_df = pd.read_excel(nic_path, dtype=str)
            else:
                nic_df = pd.read_csv(nic_path, dtype=str, low_memory=False)
            nic_df.columns = [c.strip() for c in nic_df.columns]

            nic_col = next((c for c in nic_df.columns
                            if "new meter serial" in c.lower()), None)
            if not nic_col:
                _m3_log(f"  ERROR — 'New Meter Serial No' column not found.")
                _m3_log(f"  Found: {list(nic_df.columns)[:10]}")
                _m3_progress(0.0, "Column error", ok=False); return

            _m3_log(f"  ✔  {len(nic_df):,} rows  |  key column: '{nic_col}'")
            _m3_progress(0.35, f"NIC loaded: {len(nic_df):,}")

            nic_serials = set(
                str(v).strip().split(".")[0]
                for v in nic_df[nic_col].dropna()
                if str(v).strip() not in ("", "nan", "None")
            )
            _m3_log(f"  Unique NIC serial numbers : {len(nic_serials):,}")

            # ── STEP 3  Load O&M Activity file ────────────────────────────
            _m3_log("━" * 52)
            _m3_log("STEP 3  Loading O&M Activity file…")
            _m3_progress(0.45, "Loading O&M…")

            ext_onm = os.path.splitext(onm_path)[1].lower()
            if ext_onm in (".xlsx", ".xls"):
                onm_df = pd.read_excel(onm_path, dtype=str)
            else:
                onm_df = pd.read_csv(onm_path, dtype=str, low_memory=False)
            onm_df.columns = [c.strip() for c in onm_df.columns]

            onm_mid  = _find_col(onm_df, ["Existing Meter No", "ExistingMeterNo",
                                           "existing_meter_no", "Meter No"])
            onm_date = _find_col(onm_df, ["O&M Date", "OM Date", "Date"])
            onm_type = _find_col(onm_df, ["Type of Issues", "TypeOfIssues",
                                           "Issue Type", "type_of_issues"])
            if not onm_mid or not onm_type:
                _m3_log(f"  ERROR — required O&M columns not found.")
                _m3_log(f"  Need: 'Existing Meter No', 'Type of Issues'")
                _m3_log(f"  Found: {list(onm_df.columns)[:10]}")
                _m3_progress(0.0, "Column error", ok=False); return

            _m3_log(f"  ✔  {len(onm_df):,} O&M rows")

            # Parse O&M date and keep most recent row per Meter No
            onm_df["_mid_str"] = onm_df[onm_mid].astype(str).str.strip().str.split(".").str[0]
            if onm_date:
                def _parse_onm_date(s):
                    s = str(s).strip()
                    for fmt in ("%d-%m-%Y, %H:%M", "%d-%m-%Y %H:%M",
                                "%d-%m-%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
                        try:
                            return pd.to_datetime(s, format=fmt)
                        except Exception:
                            pass
                    try:
                        return pd.to_datetime(s, dayfirst=True)
                    except Exception:
                        return pd.NaT
                onm_df["_date_parsed"] = onm_df[onm_date].apply(_parse_onm_date)
                onm_df = (onm_df.sort_values("_date_parsed", ascending=False)
                                .drop_duplicates(subset=["_mid_str"], keep="first"))
            else:
                onm_df = onm_df.drop_duplicates(subset=["_mid_str"], keep="last")

            onm_lookup = onm_df.set_index("_mid_str")[onm_type].to_dict()
            _m3_log(f"  Unique O&M meter entries : {len(onm_lookup):,}")
            _m3_progress(0.55, f"O&M loaded: {len(onm_lookup):,}")

            # ── STEP 4  VLOOKUP RF & GPRS vs Smart NIC + O&M ─────────────
            _m3_log("━" * 52)
            _m3_log("STEP 4  Adding Smart NIC + O&M columns…")
            _m3_progress(0.65, "VLOOKUP RF/GPRS vs Smart NIC + O&M…")

            def _add_nic_and_onm(df):
                if df.empty or "Meter ID" not in df.columns:
                    return df
                df = df.copy()
                df["Smart NIC"] = df["Meter ID"].apply(
                    lambda m: str(m).strip().split(".")[0]
                ).apply(lambda m: "Yes" if m in nic_serials else "")
                df["O&M"] = df["Meter ID"].apply(
                    lambda m: str(m).strip().split(".")[0]
                ).apply(lambda m: str(onm_lookup[m]).strip()
                        if m in onm_lookup and str(onm_lookup[m]).strip() not in ("", "nan", "None")
                        else "")
                return df

            rf_out   = _add_nic_and_onm(rf_df)
            gprs_out = _add_nic_and_onm(gprs_df)

            rf_nic_yes   = int((rf_out["Smart NIC"]   == "Yes").sum()) if not rf_out.empty else 0
            gprs_nic_yes = int((gprs_out["Smart NIC"] == "Yes").sum()) if not gprs_out.empty else 0
            rf_onm_hit   = int((rf_out["O&M"]   != "").sum())          if not rf_out.empty else 0
            gprs_onm_hit = int((gprs_out["O&M"] != "").sum())          if not gprs_out.empty else 0

            _m3_log(f"  RF   Smart NIC matched   : {rf_nic_yes:,}")
            _m3_log(f"  RF   Smart NIC blank      : {len(rf_out) - rf_nic_yes:,}")
            _m3_log(f"  RF   O&M matched          : {rf_onm_hit:,}")
            _m3_log(f"  GPRS Smart NIC matched   : {gprs_nic_yes:,}")
            _m3_log(f"  GPRS Smart NIC blank      : {len(gprs_out) - gprs_nic_yes:,}")
            _m3_log(f"  GPRS O&M matched          : {gprs_onm_hit:,}")
            _m3_progress(0.80, "VLOOKUP complete")

            # ── STEP 5  Build P1 / P2 / Govt static rows ─────────────────
            _m3_log("━" * 52)
            _m3_log("STEP 5  Adding P1 / P2 / Govt static section…")
            special_rows = pd.DataFrame([
                {"Meter ID": "P1",   "Communication Type": "",
                 "Installation Date": "", "Gap": "", "Days": "",
                 "Activation Status": "", "In NMS": "",
                 "Smart NIC": "", "O&M": "",
                 "Latitude": "", "Longitude": "",
                 "Consumer Number (KNO)": "", "Circle Name": "",
                 "Division Name": "", "Sub-Division Name": "", "Account Number": ""},
                {"Meter ID": "P2",   "Communication Type": "",
                 "Installation Date": "", "Gap": "", "Days": "",
                 "Activation Status": "", "In NMS": "",
                 "Smart NIC": "", "O&M": "",
                 "Latitude": "", "Longitude": "",
                 "Consumer Number (KNO)": "", "Circle Name": "",
                 "Division Name": "", "Sub-Division Name": "", "Account Number": ""},
                {"Meter ID": "Govt", "Communication Type": "",
                 "Installation Date": "", "Gap": "", "Days": "",
                 "Activation Status": "", "In NMS": "",
                 "Smart NIC": "", "O&M": "",
                 "Latitude": "", "Longitude": "",
                 "Consumer Number (KNO)": "", "Circle Name": "",
                 "Division Name": "", "Sub-Division Name": "", "Account Number": ""},
            ])
            _m3_log(f"  ✔  P1 / P2 / Govt rows added")
            _m3_progress(0.90, "P1/P2/Govt rows added")

            _state["m3_results"] = {
                "rf_out":       rf_out,
                "gprs_out":     gprs_out,
                "special_rows": special_rows,
                "stats": dict(
                    rf_total      = len(rf_out),
                    gprs_total    = len(gprs_out),
                    rf_nic_yes    = rf_nic_yes,
                    gprs_nic_yes  = gprs_nic_yes,
                    rf_onm_hit    = rf_onm_hit,
                    gprs_onm_hit  = gprs_onm_hit,
                    nic_serials   = len(nic_serials),
                ),
            }

            _m3_set_stat("m3_stat_rf",   f"{len(rf_out):,}")
            _m3_set_stat("m3_stat_gprs", f"{len(gprs_out):,}")
            _m3_set_stat("m3_stat_nic",  f"{rf_nic_yes + gprs_nic_yes:,}")

            _m3_progress(1.0, f"Done  —  RF: {len(rf_out):,}  |  GPRS: {len(gprs_out):,}")
            _m3_log("━" * 52)
            _m3_log("✅  Complete!")
            _m3_log(f"   RF   : {len(rf_out):,}  (Smart NIC: {rf_nic_yes:,}  |  O&M: {rf_onm_hit:,})")
            _m3_log(f"   GPRS : {len(gprs_out):,}  (Smart NIC: {gprs_nic_yes:,}  |  O&M: {gprs_onm_hit:,})")
            _m3_log("   P1 / P2 / Govt rows appended at bottom of RF sheet.")
            _m3_log("   Click  ▶  Download Report  to save the Excel workbook.")
            dpg.configure_item("btn_m3_dl", enabled=True)

        except Exception as e:
            _m3_log(f"ERROR: {e}\n{traceback.format_exc()}")
            _m3_progress(0.0, f"Error: {e}", ok=False)
        finally:
            dpg.configure_item("btn_m3_run", enabled=True, label="  ▶  Run Analysis")

    threading.Thread(target=_go, daemon=True).start()


# =============================================================================
#  MODULE 3  —  EXCEL EXPORT
# =============================================================================
def download_m3_report():
    if not _state["m3_results"]:
        _m3_log("No results yet — run analysis first."); return

    dpg.configure_item("btn_m3_dl", enabled=False, label="  Saving…")
    _m3_progress(0.05, "Preparing Excel…")

    try:
        from openpyxl import Workbook
        from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        ts           = datetime.now().strftime("%Y%m%d_%H%M%S")
        out          = os.path.join(_get_out_dir(), f"NonCom_SmartNIC_Report_{ts}.xlsx")
        rf_out       = _state["m3_results"]["rf_out"]
        gprs_out     = _state["m3_results"]["gprs_out"]
        special_rows = _state["m3_results"]["special_rows"]
        stats        = _state["m3_results"]["stats"]

        thin   = Side(style="thin", color="CBD5E0")
        bdr    = Border(left=thin, right=thin, top=thin, bottom=thin)
        center = Alignment(horizontal="center", vertical="center")
        left   = Alignment(horizontal="left",   vertical="center")

        H_FILL  = PatternFill("solid", fgColor="1E3A6E")
        H_FONT  = Font(color="FFFFFF", bold=True, size=10, name="Calibri")
        ALT     = PatternFill("solid", fgColor="F0F4FA")
        NIC_F   = PatternFill("solid", fgColor="FEF9C3")   # yellow — Smart NIC matched
        FOUND_F = PatternFill("solid", fgColor="DCFCE7")   # green  — In NMS
        MISS_F  = PatternFill("solid", fgColor="FEE2E2")   # red    — not In NMS
        GPRS_F  = PatternFill("solid", fgColor="DBEAFE")   # blue   — GPRS
        SPEC_F  = PatternFill("solid", fgColor="E9D5FF")   # purple — P1/P2/Govt

        def _style_hdr(ws, widths):
            for i, (cell, w) in enumerate(zip(ws[1], widths), 1):
                cell.fill = H_FILL; cell.font = H_FONT
                cell.alignment = center; cell.border = bdr
                ws.column_dimensions[get_column_letter(i)].width = w
            ws.freeze_panes = "A2"
            ws.row_dimensions[1].height = 20

        rf_cols   = list(rf_out.columns)
        gprs_cols = list(gprs_out.columns)

        # Ensure O&M column is present; add blank col if missing (backward compat)
        if "O&M" not in rf_cols:
            rf_out = rf_out.copy(); rf_out["O&M"] = ""; rf_cols = list(rf_out.columns)
        if "O&M" not in gprs_cols:
            gprs_out = gprs_out.copy(); gprs_out["O&M"] = ""; gprs_cols = list(gprs_out.columns)

        # Align special_rows columns to rf_cols
        for c in rf_cols:
            if c not in special_rows.columns:
                special_rows[c] = ""
        special_rows = special_rows[rf_cols]

        # Combine RF + P1/P2/Govt for export
        rf_export = pd.concat([rf_out, special_rows], ignore_index=True)

        rf_w   = [20, 22, 18, 8, 14, 20, 10, 12, 22, 16, 16][:len(rf_cols)]
        gprs_w = [20, 22, 18, 8, 14, 20, 12, 22, 16, 16][:len(gprs_cols)]

        while len(rf_w)   < len(rf_cols):   rf_w.append(16)
        while len(gprs_w) < len(gprs_cols): gprs_w.append(16)

        _m3_progress(0.20, "Writing RF data…")
        with pd.ExcelWriter(out, engine="openpyxl") as writer:
            rf_export.fillna("").replace({"nan": "", "None": ""}) \
                .to_excel(writer, sheet_name="RF",   index=False)
            gprs_out.fillna("").replace({"nan": "", "None": ""}) \
                .to_excel(writer, sheet_name="GPRS", index=False)
            pd.DataFrame().to_excel(writer, sheet_name="Summary", index=False)
            wb2 = writer.book

            # ── Style RF ────────────────────────────────────────────────
            _m3_progress(0.40, "Styling RF sheet…")
            ws1 = wb2["RF"]
            _style_hdr(ws1, rf_w)
            nic_col_idx = rf_cols.index("Smart NIC") if "Smart NIC" in rf_cols else -1
            in_nms_idx  = rf_cols.index("In NMS")    if "In NMS"   in rf_cols else -1
            total_data_rows = len(rf_out)  # regular rows before special
            for ri, row in enumerate(ws1.iter_rows(min_row=2, max_row=ws1.max_row,
                                                    max_col=len(rf_cols))):
                # special P1/P2/Govt rows (appended at bottom)
                if ri >= total_data_rows:
                    f = SPEC_F
                else:
                    nic_val = row[nic_col_idx].value if nic_col_idx >= 0 else ""
                    nms_val = row[in_nms_idx].value  if in_nms_idx  >= 0 else ""
                    if nic_val == "Yes":
                        f = NIC_F
                    elif nms_val == "Yes":
                        f = FOUND_F
                    elif nms_val == "No":
                        f = MISS_F if ri % 2 == 0 else ALT
                    else:
                        f = ALT if ri % 2 == 0 else PatternFill("solid", fgColor="FFFFFF")
                for cell in row:
                    cell.fill = f; cell.border = bdr; cell.alignment = center

            # ── Style GPRS ──────────────────────────────────────────────
            _m3_progress(0.60, "Styling GPRS sheet…")
            ws2 = wb2["GPRS"]
            _style_hdr(ws2, gprs_w)
            nic_col_idx_g = gprs_cols.index("Smart NIC") if "Smart NIC" in gprs_cols else -1
            for ri, row in enumerate(ws2.iter_rows(min_row=2, max_row=ws2.max_row,
                                                    max_col=len(gprs_cols))):
                nic_val = row[nic_col_idx_g].value if nic_col_idx_g >= 0 else ""
                f = NIC_F if nic_val == "Yes" else (GPRS_F if ri % 2 == 0 else ALT)
                for cell in row:
                    cell.fill = f; cell.border = bdr; cell.alignment = center

            # ── Summary sheet ────────────────────────────────────────────
            _m3_progress(0.80, "Summary…")
            ws3 = wb2["Summary"]
            ws3.delete_rows(1, ws3.max_row)
            ws3.column_dimensions["A"].width = 40
            ws3.column_dimensions["B"].width = 18
            WF = PatternFill("solid", fgColor="FFFFFF")

            def shdr(label):
                ws3.append([label, ""])
                r = ws3.max_row
                ws3.merge_cells(f"A{r}:B{r}")
                c = ws3.cell(r, 1)
                c.fill = H_FILL; c.font = H_FONT
                c.alignment = center; c.border = bdr
                ws3.row_dimensions[r].height = 18

            def srow(label, val, fill=None, bold=False):
                ws3.append([label, val])
                r = ws3.max_row
                lc = ws3.cell(r, 1); vc = ws3.cell(r, 2)
                for cell in (lc, vc):
                    cell.fill = fill or WF; cell.border = bdr
                    if bold: cell.font = Font(bold=True, size=10, name="Calibri")
                lc.alignment = left; vc.alignment = center
                ws3.row_dimensions[r].height = 16

            def blank():
                ws3.append(["", ""]); r = ws3.max_row
                for c in (ws3.cell(r,1), ws3.cell(r,2)):
                    c.fill = WF; c.border = bdr
                ws3.row_dimensions[r].height = 8

            shdr("Module 3  —  Smart NIC Report")
            srow("Report Generated", datetime.now().strftime("%d %b %Y  %H:%M:%S"))
            srow("Smart NIC unique serials", stats["nic_serials"])
            blank()
            shdr("RF")
            srow("Total RF meters",          stats["rf_total"],    bold=True)
            srow("  Smart NIC matched",      stats["rf_nic_yes"],  fill=NIC_F)
            srow("  Smart NIC blank",        stats["rf_total"] - stats["rf_nic_yes"])
            srow("  O&M matched",            stats.get("rf_onm_hit", "—"))
            blank()
            shdr("GPRS")
            srow("Total GPRS meters",        stats["gprs_total"],  bold=True)
            srow("  Smart NIC matched",      stats["gprs_nic_yes"], fill=NIC_F)
            srow("  Smart NIC blank",        stats["gprs_total"] - stats["gprs_nic_yes"])
            srow("  O&M matched",            stats.get("gprs_onm_hit", "—"))
            blank()
            shdr("SPECIAL ROWS (RF sheet — bottom)")
            srow("P1",   "Manually added — not from any module", fill=SPEC_F)
            srow("P2",   "Manually added — not from any module", fill=SPEC_F)
            srow("Govt", "Manually added — not from any module", fill=SPEC_F)
            blank()
            shdr("COLOUR LEGEND")
            srow("Yellow — Smart NIC matched (Yes)",  "", fill=NIC_F)
            srow("Green  — RF meter found in NMS",    "", fill=FOUND_F)
            srow("Blue   — GPRS row",                 "", fill=GPRS_F)
            srow("Purple — P1 / P2 / Govt meter",     "", fill=SPEC_F)

        _m3_progress(1.0, f"Saved: {os.path.basename(out)}")
        _m3_log(f"\n💾  Report saved →\n   {out}")
        _m3_log(f"\n   Sheets:  RF ({stats['rf_total']:,} + 3 special)  |  GPRS ({stats['gprs_total']:,})  |  Summary")

    except Exception as e:
        _m3_log(f"Save error: {e}\n{traceback.format_exc()}")
        _m3_progress(0.0, f"Error: {e}", ok=False)
    finally:
        dpg.configure_item("btn_m3_dl", enabled=True, label="  ⬇  Download Report")


# =============================================================================
#  MODULE 4  —  NonCom SmartNIC Spatial Buffer  (test15 logic)
# =============================================================================
# Inputs  : NonCom SmartNIC report  (any existing report xlsx)
#           WC Smart NIC Planning   (MEG planning file — CSV/Excel with GPS)
# Logic   : 200 m KD-Tree spatial buffer
#             • Smart NIC column  ← nearest MEG serial numbers within 200 m
#             • P1 / P2          ← MEG inherits priority by noncom count
# Output  : NonCom_SmartNIC_P1P2_Report_<ts>.xlsx
#             Sheets: Never Communicated | GPRS | RF | Smart NIC Pending | Summary

_M5_RADIUS_M = 200


def _m4_log(msg: str):
    try:
        prev = dpg.get_value("log_m4_box")
        dpg.set_value("log_m4_box", prev + msg + "\n")
        dpg.set_y_scroll("log_m4_scroll", dpg.get_y_scroll_max("log_m4_scroll"))
    except Exception:
        pass


def _m4_progress(v: float, msg: str = "", ok: bool = True):
    try:
        dpg.set_value("prog_m4_bar", v)
        dpg.configure_item("prog_m4_bar", overlay=f"{int(v*100)}%  {msg}")
        col = GREEN if v >= 1.0 else (RED if not ok else AMBER)
        dpg.set_value("prog_m4_lbl", f"  {msg}")
        dpg.configure_item("prog_m4_lbl", color=col)
    except Exception:
        pass


def _m4_set_stat(tag, val):
    try: dpg.set_value(tag, str(val))
    except Exception: pass


def _m4_parse_geo(s):
    """Parse 'lat,lon[,alt]' string → (float, float) or (None, None)."""
    try:
        parts = str(s).split(',')
        return float(parts[0].strip()), float(parts[1].strip())
    except Exception:
        return None, None


def run_m4_analysis():
    dpg.configure_item("btn_m4_run", enabled=False, label="  Processing…")
    dpg.configure_item("btn_m4_dl",  enabled=False)
    dpg.set_value("log_m4_box", "")
    _m4_progress(0.0, "Starting…")

    def _go():
        try:
            import numpy as np
            from scipy.spatial import cKDTree

            noncom_path   = _state["m4_noncom_path"]
            planning_path = _state["m4_plan_path"]
            activity_path = _state["m4_act_path"]

            missing = [n for n, p in [
                ("NonCom SmartNIC Report", noncom_path),
                ("WC Smart NIC Planning file  (MEG / GPS)", planning_path),
                ("WC Smart NIC Activity file", activity_path),
            ] if not p]
            if missing:
                _m4_log("⚠  Please browse the following files first:")
                for m in missing: _m4_log(f"   • {m}")
                _m4_progress(0.0, "Files missing", ok=False); return

            # ── STEP 1  Load NonCom report ────────────────────────────────
            _m4_log("━" * 52)
            _m4_log("STEP 1  Loading NonCom SmartNIC Report…")
            _m4_progress(0.08, "Loading NonCom file…")

            # BUG FIX: the NonCom report is a workbook with separate "RF" and
            # "GPRS" sheets. A plain _read(path) with no sheet_name only ever
            # grabs the FIRST sheet in the file ("RF") — silently dropping the
            # GPRS sheet's rows with no error, which is why GPRS came out empty.
            #
            # GPRS meters do NOT go through the 200m spatial-buffer / Smart
            # NIC matching pipeline at all — that logic only applies to RF.
            # GPRS rows are carried through to the output exactly as they
            # appear in the NonCom report: no Smart NIC, P1, P2, or Smart NIC
            # Status columns are computed or added for them.
            def _m4_load_noncom_sheet(path, sheet_name):
                try:
                    d = pd.read_excel(path, sheet_name=sheet_name, dtype=str)
                    d.columns = [c.strip() for c in d.columns]
                    return d
                except ValueError:
                    return None   # sheet not present in this workbook

            noncom_ext = os.path.splitext(noncom_path)[1].lower()
            gprs_raw_df = None   # GPRS rows, carried through untouched — set below
            if noncom_ext in (".xlsx", ".xls"):
                rf_part   = _m4_load_noncom_sheet(noncom_path, "RF")
                gprs_part = _m4_load_noncom_sheet(noncom_path, "GPRS")
                if rf_part is not None:
                    noncom = rf_part
                    _m4_log(f"  ✔  RF sheet   : {len(rf_part):,} rows  "
                            f"(this is what feeds the spatial-buffer pipeline)")
                else:
                    # No "RF" sheet by name — fall back to whatever the file's
                    # first sheet is, same behaviour as before this fix.
                    noncom = _read(noncom_path)
                    _m4_log("  ⚠  'RF' sheet not found by name — "
                             "loaded the file's first sheet only.")
                if gprs_part is not None:
                    gprs_raw_df = gprs_part
                    _m4_log(f"  ✔  GPRS sheet : {len(gprs_part):,} rows  "
                            f"(carried through as-is — no spatial matching applied)")
                else:
                    _m4_log("  ⚠  GPRS sheet not found — output GPRS sheet will be empty.")
            else:
                noncom = _read(noncom_path)

            noncom.columns = [c.strip() for c in noncom.columns]
            _m4_log(f"  Columns: {list(noncom.columns)[:12]}")
            _m4_log(f"  ✔  {len(noncom):,} RF rows loaded for spatial matching")

            mid_col = _find_col(noncom, ["Meter ID", "MeterID", "meter_id",
                                          "New Meter Serial No"])
            ct_col  = _find_col(noncom, ["Communication Type", "Comm Type"])
            lat_col = _find_col(noncom, ["Latitude", "latitude"])
            lon_col = _find_col(noncom, ["Longitude", "longitude"])
            if not mid_col:
                _m4_log("  ERROR — 'Meter ID' column not found in NonCom file.")
                _m4_progress(0.0, "Column error", ok=False); return
            if not ct_col:
                _m4_log("  ERROR — 'Communication Type' column not found.")
                _m4_progress(0.0, "Column error", ok=False); return
            if not lat_col or not lon_col:
                _m4_log("  ERROR — Latitude/Longitude columns not found in NonCom file.")
                _m4_progress(0.0, "Column error", ok=False); return

            # Normalise
            noncom[mid_col] = noncom[mid_col].astype(str).str.strip()
            for gc in (lat_col, lon_col):
                noncom[gc] = pd.to_numeric(noncom[gc], errors='coerce')

            _m4_progress(0.18, f"NonCom loaded: {len(noncom):,}")

            # ── STEP 2  Load Planning file ────────────────────────────────
            _m4_log("━" * 52)
            _m4_log("STEP 2  Loading WC Smart NIC Planning file  (MEG / GPS)…")
            _m4_progress(0.28, "Loading Planning file…")

            planning = _read(planning_path)
            planning.columns = [c.strip() for c in planning.columns]
            _m4_log(f"  Columns: {list(planning.columns)[:12]}")

            plan_mid_col = _find_col(planning, ["New Meter Serial No",
                                                 "Scan New Meter Serial No",
                                                 "Meter Serial No", "Meter ID"])
            if not plan_mid_col:
                _m4_log("  ERROR — 'New Meter Serial No' not found in Planning file.")
                _m4_log(f"  Found: {list(planning.columns)[:10]}")
                _m4_progress(0.0, "Column error", ok=False); return

            geo_col = _find_col(planning, ["Geo Location", "GeoLocation",
                                            "geo_location", "Location"])
            if not geo_col:
                _m4_log("  ERROR — Geo Location column not found in Planning file.")
                _m4_log(f"  Found: {list(planning.columns)[:10]}")
                _m4_progress(0.0, "Column error", ok=False); return

            planning[plan_mid_col] = (
                planning[plan_mid_col].astype(str).str.strip().str.split('.').str[0]
            )
            planning[['_lat', '_lon']] = planning[geo_col].apply(
                lambda x: pd.Series(_m4_parse_geo(x))
            )

            plan_valid = planning.dropna(subset=['_lat', '_lon']).copy().reset_index(drop=True)
            nc_valid   = noncom.dropna(subset=[lat_col, lon_col]).copy().reset_index(drop=True)

            _m4_log(f"  ✔  Planning meters with GPS : {len(plan_valid):,}")
            _m4_log(f"  ✔  NonCom meters with GPS : {len(nc_valid):,}")

            if len(plan_valid) == 0:
                _m4_log("  ERROR — No planning meters with valid GPS found.")
                _m4_progress(0.0, "GPS error", ok=False); return
            if len(nc_valid) == 0:
                _m4_log("  ERROR — No NonCom meters with valid GPS found.")
                _m4_progress(0.0, "GPS error", ok=False); return

            _m4_progress(0.40, f"Planning: {len(plan_valid):,}  |  NonCom: {len(nc_valid):,}")

            # ── STEP 3  Spatial buffer (200 m KD-Tree) ────────────────────
            _m4_log("━" * 52)
            _m4_log(f"STEP 3  Spatial buffer  (radius = {_M5_RADIUS_M} m) …")
            _m4_progress(0.50, "Building KD-Tree…")

            mean_lat = float(nc_valid[lat_col].mean())
            LAT_M    = 111_320.0
            LON_M    = 111_320.0 * np.cos(np.radians(mean_lat))

            plan_xy = np.column_stack([
                plan_valid['_lon'].astype(float).values * LON_M,
                plan_valid['_lat'].astype(float).values * LAT_M,
            ])
            nc_xy = np.column_stack([
                nc_valid[lon_col].astype(float).values * LON_M,
                nc_valid[lat_col].astype(float).values * LAT_M,
            ])

            plan_serials = plan_valid[plan_mid_col].values
            nc_ids       = nc_valid[mid_col].values

            # ── Single k=1 query — matches QGIS Hub Distance logic exactly ──
            # Each NonCom meter is assigned to its ONE nearest MEG within 200 m.
            # MEG priority (P1/P2) is then based on how many NonCom meters
            # landed on it as their nearest — same count QGIS Hub Distance produces.
            meg_tree             = cKDTree(plan_xy)
            nc_dists, nc_nearest = meg_tree.query(nc_xy, k=1, workers=-1)

            # Pass 1 — count nearest-assignments per MEG to decide P1 / P2
            from collections import Counter
            nearest_counter: Counter = Counter()
            for i, (dist, j) in enumerate(zip(nc_dists, nc_nearest)):
                if dist <= _M5_RADIUS_M:
                    nearest_counter[plan_serials[j]] += 1

            meg_priority: dict = {}
            for serial, c in nearest_counter.items():
                if   c >= 5: meg_priority[serial] = 'P1'
                elif c >= 1: meg_priority[serial] = 'P2'

            p1_megs  = {k for k, v in meg_priority.items() if v == 'P1'}
            p1_count = len(p1_megs)
            p2_count = sum(1 for v in meg_priority.values() if v == 'P2')
            _m4_log(f"  P1 MEG gateways (>=5 nc nearest): {p1_count:,}")
            _m4_log(f"  P2 MEG gateways (1-4 nc nearest): {p2_count:,}")

            # Pass 2 — assign Smart NIC serial and inherit MEG priority per NonCom
            nc_smart_nic: dict = {}
            nc_p1:        dict = {}
            nc_p2:        dict = {}

            for i, (dist, j) in enumerate(zip(nc_dists, nc_nearest)):
                if dist > _M5_RADIUS_M:
                    continue                          # outside 200 m — no match
                serial = plan_serials[j]
                nc_smart_nic[nc_ids[i]] = serial
                if serial in p1_megs:
                    nc_p1[nc_ids[i]] = 'P1'
                else:
                    nc_p2[nc_ids[i]] = 'P2'

            matched = len(nc_smart_nic)
            p1_nc   = len(nc_p1)
            p2_nc   = len(nc_p2)
            _m4_log(f"  NonCom with MEG serial : {matched:,}")
            _m4_log(f"    → P1                   : {p1_nc:,}")
            _m4_log(f"    → P2                   : {p2_nc:,}")
            _m4_log(f"  No MEG within 200 m      : {len(nc_valid) - matched:,}")
            _m4_progress(0.72, f"Matched {matched:,}  (P1:{p1_nc:,}  P2:{p2_nc:,})")

            # Apply back to full noncom dataframe
            noncom['Smart NIC'] = noncom[mid_col].map(nc_smart_nic)
            noncom['P1']        = noncom[mid_col].map(nc_p1)
            noncom['P2']        = noncom[mid_col].map(nc_p2)

            # ── STEP 4  Smart NIC Status — VLOOKUP Smart NIC vs Activity ──
            _m4_log("━" * 52)
            _m4_log("STEP 4  Smart NIC Status — VLOOKUP Smart NIC serial vs Activity file…")
            _m4_progress(0.82, "Loading Activity file for Smart NIC Status…")

            act_path_m6 = activity_path   # Smart NIC Activity file (dedicated input)
            # Load Smart NIC Activity file to get installed serials
            try:
                act_ext = os.path.splitext(act_path_m6)[1].lower()
                if act_ext in (".xlsx", ".xls"):
                    act_m6 = pd.read_excel(act_path_m6, dtype=str)
                else:
                    act_m6 = pd.read_csv(act_path_m6, dtype=str, low_memory=False)
                act_m6.columns = [c.strip() for c in act_m6.columns]

                act_m4_nmid = _find_col(act_m6, ["New Meter Serial No",
                                                   "Scan New Meter Serial No",
                                                   "Meter Serial No", "Meter ID"])
                if not act_m4_nmid:
                    _m4_log("  ⚠  'New Meter Serial No' not found in Activity file — Smart NIC Status will be blank.")
                    act_installed_serials = set()
                else:
                    act_installed_serials = set(
                        str(v).strip().split(".")[0]
                        for v in act_m6[act_m4_nmid].dropna()
                        if str(v).strip() not in ("", "nan", "None")
                    )
                    _m4_log(f"  ✔  Activity file: {len(act_installed_serials):,} unique installed serials")
            except Exception as e:
                _m4_log(f"  ⚠  Could not load Activity file for Smart NIC Status: {e}")
                act_installed_serials = set()

            # VLOOKUP: Smart NIC column value vs activity installed serials
            # If the MEG serial assigned in Smart NIC col is in Activity → "Installed", else blank
            def _snic_status(snic_val):
                if pd.isna(snic_val) or str(snic_val).strip() in ("", "nan", "None"):
                    return ""
                s = str(snic_val).strip().split(".")[0]
                return "Installed" if s in act_installed_serials else ""

            noncom['Smart NIC Status'] = noncom['Smart NIC'].apply(_snic_status)

            installed_snic_count = int((noncom['Smart NIC Status'] == 'Installed').sum())
            _m4_log(f"  Smart NIC Status = Installed : {installed_snic_count:,}")
            _m4_log(f"  Smart NIC Status = blank     : {(noncom['Smart NIC Status'] == '').sum():,}")
            _m4_progress(0.90, f"Smart NIC Status done — Installed: {installed_snic_count:,}")

            # ── Build NIC -> Circle/Division/Sub-Division lookup from Planning ──
            # One authoritative row per Smart NIC straight from the planning
            # file itself (never derived from noncom rows, so it can't drift
            # when noncom is later deduplicated).
            plan_loc_cols = [c for c in
                              ["Circle Name", "Division Name", "Sub-Division Name"]
                              if c in plan_valid.columns]
            plan_loc_lookup = (
                plan_valid.drop_duplicates(subset=[plan_mid_col], keep='first')
                           .set_index(plan_mid_col)[plan_loc_cols]
                           .to_dict(orient='index')
            ) if plan_loc_cols else {}

            # ── Store ─────────────────────────────────────────────────────
            _state["m4_results"] = {
                "noncom":          noncom,
                "gprs_raw_df":     gprs_raw_df,
                "meg_priority":    meg_priority,
                "plan_loc_lookup": plan_loc_lookup,
                "mid_col":         mid_col,
                "ct_col":          ct_col,
                "stats": dict(
                    total              = len(noncom),
                    matched            = matched,
                    p1_nc              = p1_nc,
                    p2_nc              = p2_nc,
                    no_meg             = len(noncom) - matched,
                    p1_megs            = p1_count,
                    p2_megs            = p2_count,
                    installed_snic     = installed_snic_count,
                    gprs_rows          = len(gprs_raw_df) if gprs_raw_df is not None else 0,
                ),
            }

            _m4_set_stat("m4_stat_matched", f"{matched:,}")
            _m4_set_stat("m4_stat_p1",      f"{p1_nc:,}")
            _m4_set_stat("m4_stat_p2",      f"{p2_nc:,}")

            _m4_progress(1.0, f"Done  —  Matched: {matched:,}  P1:{p1_nc:,}  P2:{p2_nc:,}  Installed:{installed_snic_count:,}")
            _m4_log("━" * 52)
            _m4_log("✅  Analysis complete!")
            _m4_log(f"   Smart NIC filled     : {matched:,}")
            _m4_log(f"     P1                 : {p1_nc:,}")
            _m4_log(f"     P2                 : {p2_nc:,}")
            _m4_log(f"   Smart NIC Installed  : {installed_snic_count:,}  (MEG serial found in Activity)")
            _m4_log(f"   No MEG               : {len(noncom) - matched:,}")
            _m4_log("   Click  ⬇  Download Report  to save the Excel workbook.")
            dpg.configure_item("btn_m4_dl", enabled=True)

        except Exception as e:
            _m4_log(f"ERROR: {e}\n{traceback.format_exc()}")
            _m4_progress(0.0, f"Error: {e}", ok=False)
        finally:
            dpg.configure_item("btn_m4_run", enabled=True, label="  ▶  Run Analysis")

    threading.Thread(target=_go, daemon=True).start()


# =============================================================================
#  MODULE 4  —  EXCEL EXPORT
# =============================================================================
def download_m4_report():
    if not _state["m4_results"]:
        _m4_log("No results yet — run analysis first."); return

    dpg.configure_item("btn_m4_dl", enabled=False, label="  Saving…")
    _m4_progress(0.05, "Preparing Excel…")

    def _go():
        try:
            from openpyxl import Workbook as _WB
            from openpyxl.styles import (Font as _Font, PatternFill as _Fill,
                                          Alignment as _Align, Border as _Bdr,
                                          Side as _Side)
            from openpyxl.utils import get_column_letter as _gcl

            noncom       = _state["m4_results"]["noncom"].copy()
            gprs_raw_df  = _state["m4_results"].get("gprs_raw_df")
            meg_priority = _state["m4_results"]["meg_priority"]
            plan_loc_lookup = _state["m4_results"].get("plan_loc_lookup", {})
            ct_col       = _state["m4_results"]["ct_col"]
            stats        = _state["m4_results"]["stats"]

            ts  = datetime.now().strftime('%Y%m%d_%H%M%S')
            out = os.path.join(_get_out_dir(),
                               f'NonCom_SmartNIC_P1P2_Report_{ts}.xlsx')

            _m4_progress(0.10, "Writing workbook…")

            # ── Style helpers ─────────────────────────────────────────────
            _THIN  = _Bdr(
                left  =_Side(style='thin', color='BFBFBF'),
                right =_Side(style='thin', color='BFBFBF'),
                top   =_Side(style='thin', color='BFBFBF'),
                bottom=_Side(style='thin', color='BFBFBF'),
            )
            _CTR_A = _Align(horizontal='center', vertical='center')
            _LFT_A = _Align(horizontal='left',   vertical='center', wrap_text=False)
            _HDR_F = _Font(name='Arial', bold=True, color='FFFFFF', size=10)
            _DAT_F = _Font(name='Arial', size=9)
            _TTL_F = _Font(name='Arial', bold=True, size=13, color='1E3A6E')

            _P1_FL   = _Fill('solid', fgColor='70AD47')   # green
            _P2_FL   = _Fill('solid', fgColor='FFC000')   # amber
            _SNIC_FL = _Fill('solid', fgColor='DAE8FC')   # light blue
            _SINS_FL = _Fill('solid', fgColor='C6EFCE')   # light green — Smart NIC Status Installed
            _SHLT_FL = _Fill('solid', fgColor='EBF5FB')   # row highlight
            _ALT_FL  = _Fill('solid', fgColor='F2F2F2')
            _WHT_FL  = _Fill('solid', fgColor='FFFFFF')
            _GPRS_FL = _Fill('solid', fgColor='DBEAFE')

            def _hdr_fill(hex_c): return _Fill('solid', fgColor=hex_c)

            def _write_sheet(wb, name, df, hdr_hex='1A5276'):
                ws   = wb.create_sheet(title=name)
                hf   = _hdr_fill(hdr_hex)
                cols = list(df.columns)
                nc   = len(cols)
                for ci, cn in enumerate(cols, 1):
                    c = ws.cell(1, ci, cn)
                    c.font = _HDR_F; c.fill = hf
                    c.alignment = _CTR_A; c.border = _THIN
                ws.row_dimensions[1].height = 20
                p1_ci    = cols.index('P1')              + 1 if 'P1'              in cols else -1
                p2_ci    = cols.index('P2')              + 1 if 'P2'              in cols else -1
                snic_ci  = cols.index('Smart NIC')       + 1 if 'Smart NIC'       in cols else -1
                sstat_ci = cols.index('Smart NIC Status')+ 1 if 'Smart NIC Status' in cols else -1
                for ri, (_, row) in enumerate(df.iterrows(), 2):
                    base     = _ALT_FL if ri % 2 == 0 else _WHT_FL
                    has_snic = pd.notna(row.get('Smart NIC', None))
                    is_p1    = row.get('P1', None) == 'P1'
                    is_p2    = row.get('P2', None) == 'P2'
                    is_inst  = str(row.get('Smart NIC Status', '')).strip() == 'Installed'
                    for ci, cn in enumerate(cols, 1):
                        v    = row[cn]
                        cell = ws.cell(ri, ci, None if pd.isna(v) else v)
                        cell.border = _THIN
                        if ci == p1_ci and is_p1:
                            cell.fill = _P1_FL
                            cell.font = _Font(name='Arial', size=9, bold=True, color='FFFFFF')
                            cell.alignment = _CTR_A
                        elif ci == p2_ci and is_p2:
                            cell.fill = _P2_FL
                            cell.font = _Font(name='Arial', size=9, bold=True, color='FFFFFF')
                            cell.alignment = _CTR_A
                        elif ci == sstat_ci and is_inst:
                            cell.fill = _SINS_FL
                            cell.font = _Font(name='Arial', size=9, bold=True, color='1B5E20')
                            cell.alignment = _CTR_A
                        elif ci == snic_ci and has_snic:
                            cell.fill = _SNIC_FL
                            cell.font = _DAT_F; cell.alignment = _LFT_A
                        elif has_snic:
                            cell.fill = _SHLT_FL
                            cell.font = _DAT_F; cell.alignment = _LFT_A
                        else:
                            cell.fill = base
                            cell.font = _DAT_F; cell.alignment = _LFT_A
                for ci, cn in enumerate(cols, 1):
                    max_w = len(cn)
                    for _, row in df.iterrows():
                        v = str(row[cn]) if pd.notna(row[cn]) else ''
                        max_w = max(max_w, min(len(v), 52))
                    ws.column_dimensions[_gcl(ci)].width = max_w + 2
                ws.freeze_panes = 'A2'
                ws.auto_filter.ref = ws.dimensions

            # ── Prepare subset DFs ────────────────────────────────────────
            # noncom now contains ONLY RF rows (it's what fed the spatial
            # buffer), so the GPRS sheet comes from gprs_raw_df instead —
            # the NonCom report's GPRS sheet, carried through exactly as-is,
            # with no Smart NIC / P1 / P2 / Smart NIC Status columns added.
            ct_up    = noncom[ct_col].astype(str).str.strip().str.upper()
            rf_df    = noncom[ct_up == 'RF'].reset_index(drop=True)
            gprs_df  = (gprs_raw_df.reset_index(drop=True)
                        if gprs_raw_df is not None else pd.DataFrame())
            snic_df  = noncom[noncom['Smart NIC'].notna()].reset_index(drop=True)

            # ── Smart NIC To Be Installed — one row per Smart NIC ─────────
            # Built with an explicit groupby aggregation (NOT drop_duplicates)
            # so Priority can never silently change depending on row order:
            # Priority is derived directly from meg_priority (the same dict
            # that decided P1/P2 in the first place), and Circle/Division/
            # Sub-Division come from the Planning file lookup — never from
            # whichever noncom row happens to survive a dedup.
            install_df = (
                snic_df.groupby('Smart NIC', as_index=False)
                       .agg(**{'Meter Count': ('Smart NIC', 'count')})
            )
            install_df['Priority'] = install_df['Smart NIC'].map(meg_priority)
            install_df['Circle Name'] = install_df['Smart NIC'].map(
                lambda s: plan_loc_lookup.get(s, {}).get('Circle Name', ''))
            install_df['Division Name'] = install_df['Smart NIC'].map(
                lambda s: plan_loc_lookup.get(s, {}).get('Division Name', ''))
            install_df['Sub-Division Name'] = install_df['Smart NIC'].map(
                lambda s: plan_loc_lookup.get(s, {}).get('Sub-Division Name', ''))
            install_df = install_df.rename(
                columns={'Smart NIC': 'Smart NIC To Be Installed'})
            install_df = install_df[
                ['Smart NIC To Be Installed', 'Priority', 'Circle Name',
                 'Division Name', 'Sub-Division Name', 'Meter Count']
            ].sort_values(
                by=['Priority', 'Meter Count'],
                ascending=[True, False]
            ).reset_index(drop=True)

            # ── Never Communicated — RF rows + GPRS rows merged ────────────
            # GPRS rows are merged in here too (per request), in addition to
            # still having their own standalone "GPRS" sheet below. Since
            # GPRS never goes through the spatial-buffer step, the merged-in
            # rows naturally come out with blank Smart NIC / P1 / P2 /
            # Smart NIC Status / In NMS — that's accurate, not a bug: no
            # spatial match was ever computed for them.
            never_comm_df = pd.concat([noncom, gprs_df], ignore_index=True)

            wb = _WB()
            wb.remove(wb.active)
            _m4_progress(0.30, "Writing sheets…")

            _write_sheet(wb, 'Never Communicated', _reorder_columns(never_comm_df), '1A5276')
            _write_sheet(wb, 'GPRS',               _reorder_columns(gprs_df), '154360')
            _write_sheet(wb, 'RF',                 _reorder_columns(rf_df),   '1B4F72')
            _write_sheet(wb, 'Smart NIC Pending',  _reorder_columns(snic_df), '1A5276')

            # ── Smart NIC To Be Installed sheet ───────────────────────────
            ws_i = wb.create_sheet('Smart NIC To Be Installed')
            i_cols = list(install_df.columns)
            for ci, cn in enumerate(i_cols, 1):
                c = ws_i.cell(1, ci, cn)
                c.font = _HDR_F; c.fill = _hdr_fill('1A5276')
                c.alignment = _CTR_A; c.border = _THIN
            ws_i.row_dimensions[1].height = 20
            pr_ci = i_cols.index('Priority') + 1
            for ri, (_, row) in enumerate(install_df.iterrows(), 2):
                base = _ALT_FL if ri % 2 == 0 else _WHT_FL
                for ci, cn in enumerate(i_cols, 1):
                    v = row[cn]
                    cell = ws_i.cell(ri, ci, None if pd.isna(v) else v)
                    cell.border = _THIN
                    if ci == pr_ci and v == 'P1':
                        cell.fill = _P1_FL
                        cell.font = _Font(name='Arial', size=9, bold=True, color='FFFFFF')
                        cell.alignment = _CTR_A
                    elif ci == pr_ci and v == 'P2':
                        cell.fill = _P2_FL
                        cell.font = _Font(name='Arial', size=9, bold=True, color='FFFFFF')
                        cell.alignment = _CTR_A
                    else:
                        cell.fill = base
                        cell.font = _DAT_F; cell.alignment = _LFT_A
            for ci, cn in enumerate(i_cols, 1):
                max_w = len(cn)
                for _, row in install_df.iterrows():
                    v = str(row[cn]) if pd.notna(row[cn]) else ''
                    max_w = max(max_w, min(len(v), 52))
                ws_i.column_dimensions[_gcl(ci)].width = max_w + 2
            ws_i.freeze_panes = 'A2'
            ws_i.auto_filter.ref = ws_i.dimensions

            # ── Summary sheet ─────────────────────────────────────────────
            _m4_progress(0.75, "Writing Summary…")
            ws_s = wb.create_sheet('Summary')
            ws_s.merge_cells('A1:C1')
            t = ws_s['A1']
            t.value     = 'NonCom Smart NIC — Spatial Buffer Report'
            t.font      = _TTL_F
            t.alignment = _CTR_A
            t.fill      = _Fill('solid', fgColor='D6EAF8')
            ws_s.row_dimensions[1].height = 28
            ts_str = datetime.now().strftime('%d-%m-%Y %H:%M')
            ws_s.merge_cells('A2:C2')
            ws_s['A2'] = (f'Generated: {ts_str}  |  '
                          f'Spatial buffer radius: {_M5_RADIUS_M} m  |  '
                          'Source: WC Smart NIC Planning (MEG meters)')
            ws_s['A2'].font      = _Font(name='Arial', size=9, italic=True, color='888888')
            ws_s['A2'].alignment = _CTR_A
            ws_s.column_dimensions['A'].width = 46
            ws_s.column_dimensions['B'].width = 12
            ws_s.column_dimensions['C'].width = 42

            def _shdr(r, c, txt, bg='1A5276'):
                cl = ws_s.cell(r, c, txt)
                cl.font = _HDR_F; cl.fill = _hdr_fill(bg)
                cl.alignment = _CTR_A; cl.border = _THIN

            def _srow(r, label, val, bg='FFFFFF', bold=False, fg='000000'):
                lc = ws_s.cell(r, 1, label)
                vc = ws_s.cell(r, 2, val)
                for cl in (lc, vc):
                    cl.font = _Font(name='Arial', size=10, bold=bold, color=fg)
                    cl.fill = _Fill('solid', fgColor=bg)
                    cl.border = _THIN
                lc.alignment = _LFT_A
                vc.alignment = _CTR_A

            _shdr(4, 1, 'Category'); _shdr(4, 2, 'Count')
            _srow(5,  'Total Never Communicated Meters',                len(never_comm_df),       'F2F2F2', True)
            _srow(6,  '  — RF',                                         len(rf_df))
            _srow(7,  '  — GPRS',                                       len(gprs_df))
            _srow(8,  'Meters with MEG Serial in Smart NIC column',     len(snic_df),           'EBF5FB', True)
            _srow(9,  '  — P1  (falls under P1 MEG  — >=5 nc nearest)', stats['p1_nc'],         'D5E8D4', False, '1E6B35')
            _srow(10, '  — P2  (falls under P2 MEG  — 1–4 nc nearest)', stats['p2_nc'],         'FEF9C3', False, '7D5A00')
            _srow(11, '  — Smart NIC Status = Installed (MEG in Activity)', stats.get('installed_snic', 0), 'C6EFCE', False, '1B5E20')
            _srow(12, 'Meters with NO MEG within 200 m',                noncom['Smart NIC'].isna().sum(), 'F2F2F2')
            _srow(13, 'P1 MEG gateways (>=5 NonCom meters nearest)',  stats['p1_megs'],       'D5E8D4', True)
            _srow(14, 'P2 MEG gateways (1–4 NonCom meters nearest)',  stats['p2_megs'],       'FEF9C3', True)

            _shdr(16, 1, 'Colour'); _shdr(16, 2, 'Meaning', '1A5276')
            legend = [
                ('P1  (green)',            '70AD47', 'NonCom meter under P1 MEG buffer (>5 meters in 200m)'),
                ('P2  (amber)',            'FFC000', 'NonCom meter under P2 MEG buffer (1–5 meters in 200m)'),
                ('Smart NIC (blue)',       'DAE8FC', 'Cell has planning MEG serial(s) within 200m'),
                ('Smart NIC Status (green)', 'C6EFCE', 'MEG serial found in Activity file — Installed'),
                ('Row (light blue)',       'EBF5FB', 'Row has MEG serial assigned'),
            ]
            for i, (label, bg, desc) in enumerate(legend, 17):
                lc = ws_s.cell(i, 1, label)
                dc = ws_s.cell(i, 2, '')
                mc = ws_s.cell(i, 3, desc)
                lc.fill = _Fill('solid', fgColor=bg)
                lc.font = _Font(name='Arial', size=9, bold=True)
                lc.alignment = _CTR_A; lc.border = _THIN; dc.border = _THIN
                mc.font = _Font(name='Arial', size=9); mc.alignment = _LFT_A
            ws_s.freeze_panes = 'A4'

            wb.save(out)
            _m4_progress(1.0, f"Saved: {os.path.basename(out)}")
            _m4_log(f"\n💾  Report saved →\n   {out}")
            _m4_log(f"\n   Sheets:  Never Communicated ({len(never_comm_df):,})"
                    f"  |  GPRS ({len(gprs_df):,})"
                    f"  |  RF ({len(rf_df):,})"
                    f"  |  Smart NIC Pending ({len(snic_df):,})"
                    f"  |  Smart NIC To Be Installed ({len(install_df):,})"
                    f"  |  Summary")

        except Exception as e:
            _m4_log(f"Save error: {e}\n{traceback.format_exc()}")
            _m4_progress(0.0, f"Error: {e}", ok=False)
        finally:
            dpg.configure_item("btn_m4_dl", enabled=True,
                               label="  ⬇  Download Report")

    threading.Thread(target=_go, daemon=True).start()


# =============================================================================
#  MODULE 4.5  —  NEED TO CONVERT GPRS (GOVT)
# =============================================================================
# Inputs  : Module 4 output report  (NonCom_SmartNIC_P1P2_Report_*.xlsx)
#           Govt meter list          — browsed file  OR  pasted text (one per line)
# Logic   : VLOOKUP  "Meter ID"  (report)  vs  "meter number"  (govt list)
#             • Found  → "Need To Convert GPRS (Govt)"  =  matching govt meter number
#             • Not found  → blank
# Output  : Same workbook, re-saved with the new column added to every
#           per-meter sheet (Never Communicated / GPRS / RF / Smart NIC Pending).
#           "Smart NIC To Be Installed" and "Summary" are left untouched since
#           they are aggregated by gateway, not by individual meter.

def _m45_log(msg: str):
    try:
        prev = dpg.get_value("log_m45_box")
        dpg.set_value("log_m45_box", prev + msg + "\n")
        dpg.set_y_scroll("log_m45_scroll", dpg.get_y_scroll_max("log_m45_scroll"))
    except Exception:
        pass


def _m45_progress(v: float, msg: str = "", ok: bool = True):
    try:
        dpg.set_value("prog_m45_bar", v)
        dpg.configure_item("prog_m45_bar", overlay=f"{int(v*100)}%  {msg}")
        col = GREEN if v >= 1.0 else (RED if not ok else AMBER)
        dpg.set_value("prog_m45_lbl", f"  {msg}")
        dpg.configure_item("prog_m45_lbl", color=col)
    except Exception:
        pass


def _m45_normalize_meter(v) -> str:
    """
    Make a meter number comparable regardless of source format:
      22262118        (int, from govt xlsx)
      '22262118'      (str, from NonCom report)
      '22262118.0'    (str, if it ever round-tripped through float)
      ' 22262118 '    (stray whitespace from copy-paste)
    All of these must normalize to the same key: '22262118'.
    """
    s = str(v).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def _m45_parse_pasted_meters(text: str) -> set:
    """
    Pull meter numbers out of free-form pasted text.
    Accepts one-per-line, comma-separated, or space-separated — splits on
    any run of non-digit characters so stray tabs/commas/extra spaces from
    a copy-paste don't break the match.
    """
    import re
    tokens = re.split(r"[^0-9]+", text)
    return {t for t in tokens if t}


def run_m45_analysis(pasted_text: str = ""):
    dpg.configure_item("btn_m45_run", enabled=False, label="  Processing…")
    dpg.configure_item("btn_m45_dl",  enabled=False)
    dpg.set_value("log_m45_box", "")
    _m45_progress(0.0, "Starting…")

    def _go():
        try:
            report_path = _state["m45_report_path"]
            govt_path   = _state["m45_govt_path"]

            if not report_path:
                _m45_log("⚠  Please browse the Module 4 output report first.")
                _m45_progress(0.0, "File missing", ok=False); return

            if not govt_path and not pasted_text.strip():
                _m45_log("⚠  Provide a Govt meter list — either browse a file")
                _m45_log("   or paste meter numbers into the box below.")
                _m45_progress(0.0, "Govt list missing", ok=False); return

            # ── STEP 1  Load the Module 4 report workbook (ALL sheets) ─────
            _m45_log("━" * 52)
            _m45_log("STEP 1  Loading NonCom / Smart NIC report…")
            _m45_progress(0.10, "Loading report workbook…")

            import openpyxl
            wb = openpyxl.load_workbook(report_path, data_only=True)
            _m45_log(f"  Sheets found: {wb.sheetnames}")

            # Per-meter sheets only — these are the ones that have a
            # "Meter ID" column. "Smart NIC To Be Installed" and "Summary"
            # are aggregated/derived sheets and are skipped.
            target_sheets = [s for s in wb.sheetnames
                              if s not in ("Smart NIC To Be Installed", "Summary")]

            sheet_dfs = {}
            for sn in target_sheets:
                ws = wb[sn]
                rows = list(ws.iter_rows(values_only=True))
                if not rows:
                    continue
                header = [str(h).strip() if h is not None else "" for h in rows[0]]
                df = pd.DataFrame(rows[1:], columns=header)
                sheet_dfs[sn] = df
                _m45_log(f"  • {sn}: {len(df):,} rows")
            wb.close()

            if not sheet_dfs:
                _m45_log("  ERROR — no readable sheets in report.")
                _m45_progress(0.0, "No data", ok=False); return

            # ── STEP 2  Build the Govt meter lookup  ────────────────────────
            # A dict, not a set — we need to return THE GOVT FILE'S OWN VALUE
            # for a match, not just a True/False flag. Key = normalized string
            # (for matching), value = original value exactly as it appeared in
            # the govt source (so an int like 22262118 stays an int on output).
            _m45_log("━" * 52)
            _m45_log("STEP 2  Building Govt meter lookup…")
            _m45_progress(0.30, "Loading Govt meters…")

            govt_lookup = {}   # normalized_key -> original govt value

            if govt_path:
                govt_df = _read(govt_path)
                govt_df.columns = [c.strip() for c in govt_df.columns]
                govt_col = _find_col(govt_df, [
                    "meter number", "Meter Number", "Meter No",
                    "Meter ID", "MeterID",
                ])
                if not govt_col:
                    _m45_log(f"  ERROR — couldn't find a meter-number column.")
                    _m45_log(f"  Found columns: {list(govt_df.columns)}")
                    _m45_progress(0.0, "Column error", ok=False); return
                n_from_file = 0
                for v in govt_df[govt_col]:
                    if str(v).strip() and str(v).strip().lower() != "nan":
                        govt_lookup[_m45_normalize_meter(v)] = v
                        n_from_file += 1
                _m45_log(f"  ✔  {n_from_file:,} meters from file "
                         f"(column: '{govt_col}')")

            if pasted_text.strip():
                pasted_meters = _m45_parse_pasted_meters(pasted_text)
                for v in pasted_meters:
                    govt_lookup.setdefault(_m45_normalize_meter(v), v)
                _m45_log(f"  ✔  {len(pasted_meters):,} meters from pasted text")

            if not govt_lookup:
                _m45_log("  ERROR — Govt meter list is empty after parsing.")
                _m45_progress(0.0, "Empty list", ok=False); return

            _m45_log(f"  ➜  {len(govt_lookup):,} unique Govt meters total")

            # ── STEP 3  VLOOKUP  Meter ID  vs  Govt meter lookup ────────────
            _m45_log("━" * 52)
            _m45_log("STEP 3  Matching Meter ID against Govt list…")
            _m45_progress(0.55, "Matching…")

            new_col = "Need To Convert GPRS (Govt)"
            matched_total = 0

            for sn, df in sheet_dfs.items():
                mid_col = _find_col(df, ["Meter ID", "MeterID", "meter_id"])
                if not mid_col:
                    _m45_log(f"  ⚠  '{sn}' has no Meter ID column — skipped.")
                    continue
                norm_ids = df[mid_col].apply(_m45_normalize_meter)
                # .map() looked like the right tool here (same O(1) hash lookup
                # as .isin() on a set, but returning the matched VALUE) — but
                # pandas Series.map() builds its result as a single homogeneous
                # array internally, so mixing real govt ints (22262118) with ""
                # for non-matches makes it upcast EVERYTHING to float64 before
                # we ever get to touch it: 22262118 silently becomes 22262118.0.
                # Switching to a plain Python .apply(dict.get) avoids that
                # internal array step entirely — each cell keeps its own type.
                df[new_col] = norm_ids.apply(lambda k: govt_lookup.get(k, ""))
                n = int((df[new_col] != "").sum())
                matched_total += n
                _m45_log(f"  • {sn}: {n:,} / {len(df):,} matched")

            _m45_progress(0.80, f"Matched {matched_total:,} rows")

            # ── STEP 4  Build the Remark column  ────────────────────────────
            # Priority order — FIRST matching rule wins:
            #   1. Need To Convert GPRS (Govt) not blank → Plan to convert RF to GPRS
            #   2. O&M says exactly "nic card replace"   → NIC Card Replace
            #   3. Smart NIC Status = Installed          → Gateway in range/No communication
            #   4. P1 column has a value                 → P1
            #      P2 column has a value                 → P2
            #      (these two never co-occur in this data)
            #   5. Activation Status = False AND In NMS = Yes (specifically) → False/in NMS
            #   6. Activation Status = False (alone)     → False
            #   7. In NMS = Yes                          → In NMS
            #   8. everything else                       → Scatterd /Need Planning
            #
            # Rules 3 and 4 sit ABOVE the False/NMS checks on purpose: a row
            # with Smart NIC Status=Installed, or with P1/P2 set, must keep
            # that remark even if Activation Status is also False — the
            # False/NMS checks should never get a chance to claim it first.
            _m45_log("━" * 52)
            _m45_log("STEP 4  Building Remark column…")
            _m45_progress(0.85, "Building remarks…")

            remark_col = "Remark"

            def _m45_is_blank(v) -> bool:
                return v is None or pd.isna(v) or str(v).strip() == ""

            def _m45_remark_for_row(row, govt_col_name):
                # 1. Govt GPRS conversion — checked first, overrides everything else
                if not _m45_is_blank(row.get(govt_col_name)):
                    return "Plan to convert RF to GPRS"

                # 2. O&M says specifically "NIC Card Replace" — any case/format
                #    (NOT a partial match like "NIC Card Faulty" or
                #    "NIC Card Re-Inserted", which mean something different)
                om_val = row.get("O&M")
                if not _m45_is_blank(om_val) and "nic card replace" in str(om_val).lower():
                    return "NIC Card Replace"

                # 3. Smart NIC Status = Installed → gateway is already in
                #    range and reachable, so the "never communicated" status
                #    points to a comms problem at the meter, not a missing
                #    gateway.
                snic_status_val = row.get("Smart NIC Status")
                if (not _m45_is_blank(snic_status_val)
                        and str(snic_status_val).strip().lower() == "installed"):
                    return "Gateway in range/No communication"

                # 4. P1 column has a value → remark "P1"
                #    P2 column has a value → remark "P2"
                #    (these never both fire on the same row in this data —
                #    each meter is tagged as either P1 priority or P2 priority,
                #    never both)
                p1_set = not _m45_is_blank(row.get("P1"))
                p2_set = not _m45_is_blank(row.get("P2"))
                if p1_set:
                    return "P1"
                if p2_set:
                    return "P2"

                # 5/6. Activation Status = False, optionally combined with
                #      In NMS = Yes specifically (NOT "No" — "No" does not count)
                act_val   = row.get("Activation Status")
                is_false  = (not _m45_is_blank(act_val)
                             and str(act_val).strip().lower() == "false")
                nms_val   = row.get("In NMS")
                nms_is_yes = (not _m45_is_blank(nms_val)
                              and str(nms_val).strip().lower() == "yes")
                if is_false and nms_is_yes:
                    return "False/in NMS"
                if is_false:
                    return "False"

                # 7. In NMS = Yes
                if nms_is_yes:
                    return "In NMS"

                # 8. Nothing matched
                return "Scatterd /Need Planning"

            for sn, df in sheet_dfs.items():
                if new_col not in df.columns:
                    continue   # sheet had no Meter ID column — already skipped above
                if sn == "GPRS":
                    # GPRS sheet is carried through as-is from the NonCom
                    # report and never gets a Remark column — it's not part
                    # of the spatial-buffer / P1-P2 / NMS logic the Remark
                    # rules are built around.
                    _m45_log(f"  • {sn}: Remark column skipped (by design)")
                    continue
                df[remark_col] = df.apply(
                    lambda row: _m45_remark_for_row(row, new_col), axis=1
                )
                _m45_log(f"  • {sn}: remarks added — "
                         f"{df[remark_col].value_counts().to_dict()}")

            _state["m45_results"] = {
                "sheet_dfs":     sheet_dfs,
                "all_sheets":    wb.sheetnames,   # original order, incl. skipped ones
                "new_col":       new_col,
                "remark_col":    remark_col,
                "matched_total": matched_total,
                "govt_count":    len(govt_lookup),
                "src_path":      report_path,
            }

            _m45_set_stat("m45_stat_govt",    f"{len(govt_lookup):,}")
            _m45_set_stat("m45_stat_matched", f"{matched_total:,}")

            _m45_progress(1.0, "Done — ready to download")
            _m45_log("━" * 52)
            _m45_log(f"✔  Done. Click  ⬇  Download Report  to save the updated workbook.")

        except Exception as e:
            _m45_log(f"Error: {e}\n{traceback.format_exc()}")
            _m45_progress(0.0, f"Error: {e}", ok=False)
        finally:
            dpg.configure_item("btn_m45_run", enabled=True, label="  ▶  Run Analysis")
            dpg.configure_item("btn_m45_dl",  enabled=bool(_state.get("m45_results")))

    threading.Thread(target=_go, daemon=True).start()


def _m45_set_stat(tag, val):
    try: dpg.set_value(tag, str(val))
    except Exception: pass


# =============================================================================
#  MODULE 4.5  —  EXCEL EXPORT
# =============================================================================
def download_m45_report():
    if not _state["m45_results"]:
        _m45_log("No results yet — run analysis first."); return

    dpg.configure_item("btn_m45_dl", enabled=False, label="  Saving…")
    _m45_progress(0.05, "Preparing Excel…")

    def _go():
        try:
            from openpyxl import Workbook as _WB
            from openpyxl.styles import (Font as _Font, PatternFill as _Fill,
                                          Alignment as _Align, Border as _Bdr,
                                          Side as _Side)
            from openpyxl.utils import get_column_letter as _gcl

            res        = _state["m45_results"]
            sheet_dfs  = res["sheet_dfs"]
            new_col    = res["new_col"]
            remark_col = res.get("remark_col")
            src_path   = res["src_path"]

            ts  = datetime.now().strftime('%Y%m%d_%H%M%S')
            out = os.path.join(_get_out_dir(),
                               f'NonCom_SmartNIC_GovtGPRS_{ts}.xlsx')

            _m45_progress(0.15, "Writing workbook…")

            _THIN  = _Bdr(
                left  =_Side(style='thin', color='BFBFBF'),
                right =_Side(style='thin', color='BFBFBF'),
                top   =_Side(style='thin', color='BFBFBF'),
                bottom=_Side(style='thin', color='BFBFBF'),
            )
            _CTR_A = _Align(horizontal='center', vertical='center')
            _LFT_A = _Align(horizontal='left',   vertical='center', wrap_text=False)
            _HDR_F = _Font(name='Arial', bold=True, color='FFFFFF', size=10)
            _DAT_F = _Font(name='Arial', size=9)
            _ALT_FL  = _Fill('solid', fgColor='F2F2F2')
            _WHT_FL  = _Fill('solid', fgColor='FFFFFF')
            _GOVT_FL = _Fill('solid', fgColor='F8CBAD')   # peach — Govt GPRS conversion flag
            _GOVT_F  = _Font(name='Arial', size=9, bold=True, color='7F2704')

            # Remark column — one fill colour per remark category, so the
            # priority outcome is visually scannable at a glance.
            _REMARK_FILLS = {
                "Plan to convert RF to GPRS": _Fill('solid', fgColor='F8CBAD'),  # peach
                "NIC Card Replace":           _Fill('solid', fgColor='FFD966'),  # gold
                "Gateway in range/No communication": _Fill('solid', fgColor='9DC3E6'),  # blue
                "P1":                         _Fill('solid', fgColor='F4B084'),  # orange
                "P2":                         _Fill('solid', fgColor='FCE4D6'),  # pale orange
                "False/in NMS":               _Fill('solid', fgColor='FF7C80'),  # red
                "False":                      _Fill('solid', fgColor='FFC7CE'),  # light red
                "In NMS":                     _Fill('solid', fgColor='C6E0B4'),  # green
                "Scatterd /Need Planning":    _Fill('solid', fgColor='D9D9D9'),  # grey
            }
            _REMARK_F = _Font(name='Arial', size=9, bold=True, color='1A1A1A')

            def _hdr_fill(hex_c): return _Fill('solid', fgColor=hex_c)

            def _write_sheet(wb, name, df, hdr_hex='1A5276'):
                ws   = wb.create_sheet(title=name)
                hf   = _hdr_fill(hdr_hex)
                cols = list(df.columns)
                for ci, cn in enumerate(cols, 1):
                    c = ws.cell(1, ci, cn)
                    c.font = _HDR_F; c.fill = hf
                    c.alignment = _CTR_A; c.border = _THIN
                ws.row_dimensions[1].height = 20
                govt_ci   = cols.index(new_col) + 1 if new_col in cols else -1
                remark_ci = cols.index(remark_col) + 1 if remark_col in cols else -1
                for ri, (_, row) in enumerate(df.iterrows(), 2):
                    base    = _ALT_FL if ri % 2 == 0 else _WHT_FL
                    _govt_v = row.get(new_col, '')
                    is_govt = pd.notna(_govt_v) and str(_govt_v).strip() != ''
                    remark_val = row.get(remark_col, '') if remark_ci > 0 else ''
                    for ci, cn in enumerate(cols, 1):
                        v    = row[cn]
                        cell = ws.cell(ri, ci, None if pd.isna(v) or v == '' and cn == new_col
                                       else v)
                        cell.border = _THIN
                        if ci == remark_ci and remark_val in _REMARK_FILLS:
                            cell.fill = _REMARK_FILLS[remark_val]
                            cell.font = _REMARK_F
                            cell.alignment = _CTR_A
                        elif ci == govt_ci and is_govt:
                            cell.fill = _GOVT_FL
                            cell.font = _GOVT_F
                            cell.alignment = _CTR_A
                        else:
                            cell.fill = base
                            cell.font = _DAT_F; cell.alignment = _LFT_A
                for ci, cn in enumerate(cols, 1):
                    max_w = len(cn)
                    for _, row in df.iterrows():
                        v = str(row[cn]) if pd.notna(row[cn]) else ''
                        max_w = max(max_w, min(len(v), 52))
                    ws.column_dimensions[_gcl(ci)].width = max_w + 2
                ws.freeze_panes = 'A2'
                ws.auto_filter.ref = ws.dimensions

            # ── Copy through the untouched sheets (Smart NIC To Be Installed,
            #    Summary) exactly as they were in the source workbook ────────
            import openpyxl as _opx
            src_wb = _opx.load_workbook(src_path, data_only=True)

            wb = _WB()
            wb.remove(wb.active)
            _m45_progress(0.30, "Writing sheets…")

            for sn in res["all_sheets"]:
                if sn in sheet_dfs:
                    _write_sheet(wb, sn, _reorder_columns(sheet_dfs[sn]))
                else:
                    # Passthrough copy (Smart NIC To Be Installed / Summary)
                    src_ws = src_wb[sn]
                    dst_ws = wb.create_sheet(sn)
                    for row in src_ws.iter_rows():
                        for cell in row:
                            dst_ws.cell(row=cell.row, column=cell.column,
                                        value=cell.value)
                    for col_letter, dim in src_ws.column_dimensions.items():
                        dst_ws.column_dimensions[col_letter].width = dim.width
            src_wb.close()

            _m45_progress(0.90, "Saving…")
            wb.save(out)

            _m45_progress(1.0, f"Saved: {os.path.basename(out)}")
            _m45_log(f"\n💾  Report saved →\n   {out}")
            _m45_log(f"\n   Govt meters supplied : {res['govt_count']:,}")
            _m45_log(f"   Rows flagged             : {res['matched_total']:,}")

        except Exception as e:
            _m45_log(f"Save error: {e}\n{traceback.format_exc()}")
            _m45_progress(0.0, f"Error: {e}", ok=False)
        finally:
            dpg.configure_item("btn_m45_dl", enabled=True,
                               label="  ⬇  Download Report")

    threading.Thread(target=_go, daemon=True).start()


# =============================================================================
#  MODULE 5  —  NEVER COMMUNICATED DT METERS
# =============================================================================
# Sources : WFM → DT Meter Installation  (CSV / Excel)
#           HES → Communication Ever      (CSV / Excel)
# Logic   : VLOOKUP  "Scan New Meter Serial No"  (DT)
#                  vs "Meter Number"              (Comm Ever)
#           Values NOT FOUND  (#N/A)  =  Never Communicated meters
# Output  : Module7_NonCom_DT_<ts>.xlsx
#             Sheet 1  "Non Com DT"  — all never com rows
#             Sheet 2  "GPRS"          — GPRS subset
#             Sheet 3  "RF"            — RF subset
#             Sheet 4  "Summary"       — counts + aging breakdown

def _m5_log(msg: str):
    try:
        prev = dpg.get_value("log_m5_box")
        dpg.set_value("log_m5_box", prev + msg + "\n")
        dpg.set_y_scroll("log_m5_scroll", dpg.get_y_scroll_max("log_m5_scroll"))
    except Exception:
        pass

def _m5_progress(v: float, msg: str = "", ok: bool = True):
    try:
        dpg.set_value("prog_m5_bar", v)
        dpg.configure_item("prog_m5_bar", overlay=f"{int(v*100)}%  {msg}")
        col = GREEN if v >= 1.0 else (RED if not ok else AMBER)
        dpg.set_value("prog_m5_lbl", f"  {msg}")
        dpg.configure_item("prog_m5_lbl", color=col)
    except Exception:
        pass

def _m5_set_stat(tag, val):
    try: dpg.set_value(tag, str(val))
    except Exception: pass


def run_m5_analysis():
    dpg.configure_item("btn_m5_run", enabled=False, label="  Processing…")
    dpg.configure_item("btn_m5_dl",  enabled=False)
    dpg.set_value("log_m5_box", "")
    _m5_progress(0.0, "Starting…")

    def _go():
        try:
            dt_path = _state["m5_dt_path"]
            ce_path = _state["m5_ce_path"]

            missing = [n for n, p in [
                ("DT Meter Installation file", dt_path),
                ("Communication Ever file",    ce_path),
            ] if not p]
            if missing:
                _m5_log("⚠  Please browse the following files first:")
                for m in missing: _m5_log(f"   • {m}")
                _m5_progress(0.0, "Files missing", ok=False)
                return

            # ── STEP 1  Load Communication Ever ───────────────────────────
            _m5_log("━" * 52)
            _m5_log("STEP 1  Loading Communication Ever  (HES)…")
            _m5_progress(0.08, "Loading Comm Ever…")

            ce_df = _read(ce_path, want_cols=["Meter Number", "MeterNumber",
                                               "meter_number", "Meter No"])
            ce_df.columns = [c.strip() for c in ce_df.columns]
            ce_col = _find_col(ce_df, ["Meter Number", "MeterNumber",
                                        "meter_number", "Meter No"])
            if not ce_col:
                _m5_log(f"  ERROR — 'Meter Number' column not found.")
                _m5_log(f"  Columns present: {list(ce_df.columns)[:8]}")
                _m5_progress(0.0, "Column error", ok=False); return

            ce_ids = set(ce_df[ce_col].astype(str).str.strip())
            _m5_log(f"  ✔  {len(ce_ids):,} unique meters in Comm Ever")
            _m5_progress(0.18, f"Comm Ever: {len(ce_ids):,}")

            # ── STEP 2  Load DT Meter Installation ────────────────────────
            _m5_log("━" * 52)
            _m5_log("STEP 2  Loading DT Meter Installation  (WFM)…")
            _m5_progress(0.28, "Loading DT file…")

            dt_df = _read(dt_path, want_cols=[
                "Scan New Meter Serial No",
                "Communication Type",
                "Installation Date & Time",
                "Geo Location",
                "Circle Name",
                "Division Name",
                "Sub-Division Name",
            ])
            dt_df.columns = [c.strip() for c in dt_df.columns]

            mid_col  = _find_col(dt_df, ["Scan New Meter Serial No",
                                          "New Meter Serial No", "Meter Serial No"])
            ct_col   = _find_col(dt_df, ["Communication Type", "Comm Type"])
            inst_col = _find_col(dt_df, ["Installation Date & Time",
                                          "Installation Date"])
            geo_col  = _find_col(dt_df, ["Geo Location", "GeoLocation",
                                          "geo_location"])
            cir_col  = _find_col(dt_df, ["Circle Name", "CircleName", "Circle"])
            div_col  = _find_col(dt_df, ["Division Name", "DivisionName", "Division"])
            sdv_col  = _find_col(dt_df, ["Sub-Division Name", "SubDivisionName",
                                          "Sub Division Name", "SubDivision"])

            if not mid_col:
                _m5_log("  ERROR — 'Scan New Meter Serial No' column not found in DT file.")
                _m5_log(f"  Found: {list(dt_df.columns)[:8]}")
                _m5_progress(0.0, "Column error", ok=False); return
            if not ct_col:
                _m5_log("  ERROR — 'Communication Type' column not found in DT file.")
                _m5_progress(0.0, "Column error", ok=False); return

            _m5_log(f"  ✔  {len(dt_df):,} rows loaded from DT file")
            _m5_log(f"  Columns — Meter ID: '{mid_col}'  |  Comm Type: '{ct_col}'")
            _m5_log(f"  Extra — Circle:{bool(cir_col)}  Div:{bool(div_col)}  SubDiv:{bool(sdv_col)}  Geo:{bool(geo_col)}")
            _m5_progress(0.42, f"DT loaded: {len(dt_df):,}")

            # ── STEP 3  Parse Geo → Latitude / Longitude ──────────────────
            _m5_log("━" * 52)
            _m5_log("STEP 3  Parsing Geo Location → Latitude / Longitude…")

            dt_df["_mid"] = dt_df[mid_col].astype(str).str.strip()

            if geo_col:
                def _parse_geo(s):
                    try:
                        parts = str(s).strip().split(",")
                        return f"{float(parts[0].strip()):.7f}", \
                               f"{float(parts[1].strip()):.7f}"
                    except Exception:
                        return "", ""
                lats, lons = zip(*dt_df[geo_col].apply(_parse_geo))
                dt_df["Latitude"]  = list(lats)
                dt_df["Longitude"] = list(lons)
                _m5_log("  ✔  Latitude / Longitude parsed from Geo Location")
            else:
                dt_df["Latitude"]  = ""
                dt_df["Longitude"] = ""
                _m5_log("  ⚠  Geo Location not found — Lat/Lon will be blank")

            # ── STEP 4  Installation Date, Gap, Days ──────────────────────
            _m5_log("━" * 52)
            _m5_log("STEP 4  Computing Installation Date, Gap & Aging…")
            _m5_progress(0.55, "Computing aging…")

            today = pd.Timestamp(datetime.now().date())

            def _parse_inst(s):
                s = str(s).strip()
                if not s or s.lower() in ("nan", "none", ""):
                    return pd.NaT
                for fmt in ("%d-%m-%Y, %H:%M", "%d-%m-%Y %H:%M",
                            "%d-%m-%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
                    try:
                        return pd.to_datetime(s, format=fmt)
                    except Exception:
                        pass
                try:
                    return pd.to_datetime(s, dayfirst=True)
                except Exception:
                    return pd.NaT

            dt_df["Installation Date"] = (
                dt_df[inst_col].apply(_parse_inst).dt.normalize()
                if inst_col else pd.NaT
            )

            def _gap(d):
                return None if pd.isna(d) else (today - d).days

            def _band(g):
                if g is None:   return "Unknown"
                if g <= 5:      return "0-5 days"
                if g <= 30:     return "6-30 days"
                if g <= 60:     return "31-60 days"
                if g <= 90:     return "61-90 days"
                return "90+ days"

            dt_df["Gap"]  = dt_df["Installation Date"].apply(_gap)
            dt_df["Days"] = dt_df["Gap"].apply(_band)
            _m5_log("  ✔  Aging columns added  (Installation Date / Gap / Days)")

            # ── STEP 5  VLOOKUP — keep #N/A ───────────────────────────────
            _m5_log("━" * 52)
            _m5_log("STEP 5  VLOOKUP — Scan New Meter Serial No  vs  Meter Number…")
            _m5_log("        Keeping only meters NOT FOUND  (#N/A)  =  Non Com")
            _m5_progress(0.68, "VLOOKUP…")

            found_mask  = dt_df["_mid"].isin(ce_ids)
            found_count = int(found_mask.sum())
            never_df    = dt_df[~found_mask].copy().reset_index(drop=True)

            _m5_log(f"  Total DT meters         : {len(dt_df):,}")
            _m5_log(f"  Found in Comm Ever      : {found_count:,}")
            _m5_log(f"  NOT found  (#N/A)       : {len(never_df):,}  ← Non Com")

            # ── STEP 6  Build output columns ──────────────────────────────
            _m5_log("━" * 52)
            _m5_log("STEP 6  Building output…")
            _m5_progress(0.80, "Building output columns…")

            never_df["Meter ID"]            = never_df["_mid"]
            never_df["Communication Type"]  = (
                never_df[ct_col].astype(str).str.strip() if ct_col else ""
            )
            never_df["Circle"]       = never_df[cir_col].astype(str).str.strip() if cir_col else ""
            never_df["Division"]     = never_df[div_col].astype(str).str.strip() if div_col else ""
            never_df["Sub-Division"] = never_df[sdv_col].astype(str).str.strip() if sdv_col else ""

            OUT_COLS = ["Meter ID", "Communication Type",
                        "Installation Date", "Gap", "Days",
                        "Latitude", "Longitude",
                        "Circle", "Division", "Sub-Division"]
            never_out = never_df[[c for c in OUT_COLS if c in never_df.columns]].copy()

            # Communication type subsets
            ct_up    = never_out["Communication Type"].astype(str).str.strip().str.upper()
            gprs_df  = never_out[ct_up == "GPRS"].reset_index(drop=True)
            rf_df    = never_out[ct_up == "RF"].reset_index(drop=True)
            other_df = never_out[~ct_up.isin(["GPRS", "RF"])].reset_index(drop=True)

            _m5_log(f"  GPRS  : {len(gprs_df):,}")
            _m5_log(f"  RF    : {len(rf_df):,}")
            if len(other_df):
                _m5_log(f"  Other : {len(other_df):,}  "
                        f"({other_df['Communication Type'].unique().tolist()})")

            # Aging breakdown
            aging_order = ["0-5 days", "6-30 days", "31-60 days",
                           "61-90 days", "90+ days", "Unknown"]
            aging_summary = (
                never_out.groupby("Days", sort=False)
                .size().reset_index(name="Count")
            )
            aging_summary["_ord"] = aging_summary["Days"].map(
                {v: i for i, v in enumerate(aging_order)})
            aging_summary = (aging_summary.sort_values("_ord")
                             .drop(columns="_ord"))

            _state["m5_results"] = {
                "never_out":     never_out,
                "gprs_df":       gprs_df,
                "rf_df":         rf_df,
                "aging_summary": aging_summary,
                "stats": dict(
                    dt_total    = len(dt_df),
                    ce_total    = len(ce_ids),
                    found       = found_count,
                    never       = len(never_df),
                    gprs        = len(gprs_df),
                    rf          = len(rf_df),
                    today_str   = today.strftime("%d-%m-%Y"),
                    dt_file     = os.path.basename(dt_path or "—"),
                    ce_file     = os.path.basename(ce_path or "—"),
                ),
            }

            _m5_set_stat("m5_stat_never", f"{len(never_df):,}")
            _m5_set_stat("m5_stat_gprs",  f"{len(gprs_df):,}")
            _m5_set_stat("m5_stat_rf",    f"{len(rf_df):,}")

            _m5_progress(1.0,
                f"Done  —  {len(never_df):,} never-communicated DT meters")
            _m5_log("━" * 52)
            _m5_log(f"✅  Complete!  {len(never_df):,} Non Com DT meters found")
            _m5_log(f"   GPRS : {len(gprs_df):,}   RF : {len(rf_df):,}")
            _m5_log("   Click  ▶  Download Report  to save the Excel workbook.")
            dpg.configure_item("btn_m5_dl", enabled=True)

        except Exception as e:
            _m5_log(f"ERROR: {e}\n{traceback.format_exc()}")
            _m5_progress(0.0, f"Error: {e}", ok=False)
        finally:
            dpg.configure_item("btn_m5_run", enabled=True,
                               label="  ▶  Run Analysis")

    threading.Thread(target=_go, daemon=True).start()


# =============================================================================
#  MODULE 5  —  EXCEL EXPORT
# =============================================================================
def download_m5_report():
    if not _state["m5_results"]:
        _m5_log("No results yet — run analysis first."); return

    dpg.configure_item("btn_m5_dl", enabled=False, label="  Saving…")
    _m5_progress(0.05, "Preparing Excel…")

    def _go():
        try:
            import xlsxwriter

            ts          = datetime.now().strftime("%Y%m%d_%H%M%S")
            out         = os.path.join(_get_out_dir(),
                                       f"Module7_NonCom_DT_{ts}.xlsx")
            never_out   = _state["m5_results"]["never_out"]
            gprs_df     = _state["m5_results"]["gprs_df"]
            rf_df       = _state["m5_results"]["rf_df"]
            aging_sum   = _state["m5_results"]["aging_summary"]
            stats       = _state["m5_results"]["stats"]

            wb = xlsxwriter.Workbook(out, {"constant_memory": True})

            def _fmt(**kw):
                base = dict(font_name="Calibri", font_size=10,
                            border=1, border_color="CBD5E0",
                            valign="vcenter", align="center")
                base.update(kw)
                return wb.add_format(base)

            HDR   = _fmt(bg_color="1A2744", font_color="FFFFFF", bold=True)
            WHITE = _fmt(bg_color="FFFFFF")
            ALT   = _fmt(bg_color="F0F4FA")
            GPRS  = _fmt(bg_color="DBEAFE")
            RF    = _fmt(bg_color="DCFCE7")
            LEFT  = _fmt(bg_color="FFFFFF", align="left")
            BOLD_L= _fmt(bg_color="FFFFFF", bold=True, align="left")
            BOLD  = _fmt(bg_color="FFFFFF", bold=True)
            WARN  = _fmt(bg_color="FED7AA", bold=True)
            SEC   = _fmt(bg_color="1A2744", font_color="FFFFFF",
                         bold=True, align="center")

            AGING_FMT = {
                "0-5 days":   _fmt(bg_color="DCFCE7"),   # green
                "6-30 days":  _fmt(bg_color="FEF9C3"),   # yellow
                "31-60 days": _fmt(bg_color="FED7AA"),   # orange
                "61-90 days": _fmt(bg_color="FECACA"),   # light red
                "90+ days":   _fmt(bg_color="FCA5A5"),   # red
            }
            AGING_LEFT = {
                "0-5 days":   _fmt(bg_color="DCFCE7", align="left"),
                "6-30 days":  _fmt(bg_color="FEF9C3", align="left"),
                "31-60 days": _fmt(bg_color="FED7AA", align="left"),
                "61-90 days": _fmt(bg_color="FECACA", align="left"),
                "90+ days":   _fmt(bg_color="FCA5A5", align="left"),
            }

            COLS   = list(never_out.columns)
            WIDTHS = [22, 20, 18, 10, 14, 14, 14, 18, 22, 22]
            while len(WIDTHS) < len(COLS):
                WIDTHS.append(16)

            def _hdr(ws, cols, widths):
                for ci, (col, w) in enumerate(zip(cols, widths)):
                    ws.write(0, ci, col, HDR)
                    ws.set_column(ci, ci, w)
                ws.freeze_panes(1, 0)
                ws.set_row(0, 20)

            def _dstr(d):
                if pd.isna(d) or d is None: return ""
                try: return d.strftime("%d-%m-%Y")
                except Exception: return ""

            def _gstr(g):
                if g is None or (isinstance(g, float) and pd.isna(g)) or g == "":
                    return ""
                try: return str(int(g))
                except Exception: return ""

            def _cstr(v):
                s = str(v) if v not in (None, "", "nan", "None", "NaT") else ""
                return s

            inst_idx = COLS.index("Installation Date") if "Installation Date" in COLS else -1
            gap_idx  = COLS.index("Gap")               if "Gap"               in COLS else -1
            days_idx = COLS.index("Days")              if "Days"              in COLS else -1
            ct_idx   = COLS.index("Communication Type") if "Communication Type" in COLS else -1

            def _write_rows(ws, df):
                for ri, row in enumerate(df.itertuples(index=False)):
                    days_val = _cstr(row[days_idx]) if days_idx >= 0 else ""
                    ct_val   = _cstr(row[ct_idx]).strip().upper() if ct_idx >= 0 else ""
                    if days_val in AGING_FMT:
                        f = AGING_FMT[days_val]
                    elif ct_val == "GPRS":
                        f = GPRS
                    elif ct_val == "RF":
                        f = RF
                    else:
                        f = ALT if ri % 2 == 1 else WHITE
                    ws.set_row(ri + 1, 16)
                    for ci, v in enumerate(row):
                        if ci == inst_idx:
                            ws.write(ri + 1, ci, _dstr(v), f)
                        elif ci == gap_idx:
                            ws.write(ri + 1, ci, _gstr(v), f)
                        else:
                            ws.write(ri + 1, ci, _cstr(v), f)

            # ── Sheet 1 — Non Com DT ────────────────────────────────────
            _m5_progress(0.20, "Sheet 1: Non Com DT…")
            ws1 = wb.add_worksheet("Non Com DT")
            _hdr(ws1, COLS, WIDTHS)
            _write_rows(ws1, never_out)
            _m5_log(f"  ✔  Sheet 'Non Com DT' written: {len(never_out):,} rows")

            # ── Sheet 2 — GPRS ────────────────────────────────────────────
            _m5_progress(0.45, "Sheet 2: GPRS…")
            ws2 = wb.add_worksheet("GPRS")
            _hdr(ws2, COLS, WIDTHS)
            _write_rows(ws2, gprs_df)
            _m5_log(f"  ✔  Sheet 'GPRS' written: {len(gprs_df):,} rows")

            # ── Sheet 3 — RF ──────────────────────────────────────────────
            _m5_progress(0.60, "Sheet 3: RF…")
            ws3 = wb.add_worksheet("RF")
            _hdr(ws3, COLS, WIDTHS)
            _write_rows(ws3, rf_df)
            _m5_log(f"  ✔  Sheet 'RF' written: {len(rf_df):,} rows")

            # ── Sheet 4 — Summary ─────────────────────────────────────────
            _m5_progress(0.78, "Sheet 4: Summary…")
            ws4 = wb.add_worksheet("Summary")
            ws4.set_column(0, 0, 46)
            ws4.set_column(1, 1, 18)

            _r4 = [0]

            def sec_hdr(label):
                r = _r4[0]
                ws4.merge_range(r, 0, r, 1, label, SEC)
                ws4.set_row(r, 18); _r4[0] += 1

            def sec_row(label, val, fmt_l=LEFT, fmt_v=WHITE, bold=False):
                r = _r4[0]
                ws4.write(r, 0, label, BOLD_L if bold else fmt_l)
                ws4.write(r, 1, val,   BOLD   if bold else fmt_v)
                ws4.set_row(r, 16); _r4[0] += 1

            def blank():
                r = _r4[0]
                ws4.write(r, 0, "", WHITE); ws4.write(r, 1, "", WHITE)
                ws4.set_row(r, 8); _r4[0] += 1

            sec_hdr("Module 5  —  Never Communicated DT Meters Report")
            sec_row("Report Generated",
                    datetime.now().strftime("%d %b %Y  %H:%M:%S"))
            sec_row("DT Meter File",        stats["dt_file"])
            sec_row("Communication Ever File", stats["ce_file"])
            sec_row("Analysis Date (TODAY)", stats["today_str"])
            blank()

            sec_hdr("INPUT COUNTS")
            sec_row("DT Meter Installation — total rows",      stats["dt_total"])
            sec_row("Communication Ever — unique Meter Numbers", stats["ce_total"])
            blank()

            sec_hdr("VLOOKUP RESULT  (Scan New Meter Serial No  vs  Meter Number)")
            sec_row("Found in Comm Ever  (communicated)",
                    stats["found"])
            sec_row("NOT found  (#N/A)  ←  Non Com",
                    stats["never"],
                    fmt_l=_fmt(bg_color="FED7AA", bold=True, align="left"),
                    fmt_v=WARN)
            blank()

            sec_hdr("BREAKDOWN BY COMMUNICATION TYPE")
            sec_row("GPRS — Never Communicated", stats["gprs"],
                    fmt_l=_fmt(bg_color="DBEAFE", align="left"),
                    fmt_v=_fmt(bg_color="DBEAFE"))
            sec_row("RF   — Never Communicated", stats["rf"],
                    fmt_l=_fmt(bg_color="DCFCE7", align="left"),
                    fmt_v=_fmt(bg_color="DCFCE7"))
            other = stats["never"] - stats["gprs"] - stats["rf"]
            if other:
                sec_row("Other comm types", other)
            blank()

            sec_hdr("AGING BREAKDOWN  (Non Com meters)")
            for _, arow in aging_sum.iterrows():
                band  = arow["Days"]
                count = int(arow["Count"])
                fmt_l = AGING_LEFT.get(band, LEFT)
                fmt_v = AGING_FMT.get(band, WHITE)
                sec_row(f"  {band}", count, fmt_l=fmt_l, fmt_v=fmt_v)
            blank()

            sec_hdr("COLOUR LEGEND  (row colour = aging band)")
            legend = [
                ("Green   — 0–5 days",    "DCFCE7"),
                ("Yellow  — 6–30 days",   "FEF9C3"),
                ("Orange  — 31–60 days",  "FED7AA"),
                ("Pink    — 61–90 days",  "FECACA"),
                ("Red     — 90+ days",    "FCA5A5"),
            ]
            for label, hex_c in legend:
                r = _r4[0]
                ws4.write(r, 0, label, _fmt(bg_color=hex_c, align="left"))
                ws4.write(r, 1, "",    _fmt(bg_color=hex_c))
                ws4.set_row(r, 16); _r4[0] += 1

            _m5_progress(0.95, "Saving…")
            wb.close()
            _m5_progress(1.0, f"Saved: {os.path.basename(out)}")
            _m5_log(f"\n💾  Report saved →\n   {out}")
            _m5_log(f"\n   Sheets: "
                    f"Non Com DT ({stats['never']:,})  |  "
                    f"GPRS ({stats['gprs']:,})  |  "
                    f"RF ({stats['rf']:,})  |  Summary")

        except Exception as e:
            _m5_log(f"Save error: {e}\n{traceback.format_exc()}")
            _m5_progress(0.0, f"Error: {e}", ok=False)
        finally:
            dpg.configure_item("btn_m5_dl", enabled=True,
                               label="  ⬇  Download Report")

    threading.Thread(target=_go, daemon=True).start()


# =============================================================================
#  MODULE 6  —  NEVER COMMUNICATED GATEWAYS
# =============================================================================
# Sources : WFM → Gateway Installation   (CSV / Excel)
#           NMS → Gateway                 (CSV / Excel)
# Logic   : VLOOKUP  "Gateway Serial Number"  (WFM)
#                  vs "node_id"                (NMS)
#           Values NOT FOUND  (#N/A)  =  Never Communicated gateways
# Output  : Module8_NonCom_Gateway_<ts>.xlsx
#             Sheet 1  "Non Com Gateway"  — all never com rows
#             Sheet 2  "Summary"            — counts + aging breakdown

def _m6_log(msg: str):
    try:
        prev = dpg.get_value("log_m6_box")
        dpg.set_value("log_m6_box", prev + msg + "\n")
        dpg.set_y_scroll("log_m6_scroll", dpg.get_y_scroll_max("log_m6_scroll"))
    except Exception:
        pass

def _m6_progress(v: float, msg: str = "", ok: bool = True):
    try:
        dpg.set_value("prog_m6_bar", v)
        dpg.configure_item("prog_m6_bar", overlay=f"{int(v*100)}%  {msg}")
        col = GREEN if v >= 1.0 else (RED if not ok else AMBER)
        dpg.set_value("prog_m6_lbl", f"  {msg}")
        dpg.configure_item("prog_m6_lbl", color=col)
    except Exception:
        pass

def _m6_set_stat(tag, val):
    try: dpg.set_value(tag, str(val))
    except Exception: pass


def run_m6_analysis():
    dpg.configure_item("btn_m6_run", enabled=False, label="  Processing…")
    dpg.configure_item("btn_m6_dl",  enabled=False)
    dpg.set_value("log_m6_box", "")
    _m6_progress(0.0, "Starting…")

    def _go():
        try:
            gw_path  = _state["m6_gw_path"]
            nms_path = _state["m6_nms_path"]

            missing = [n for n, p in [
                ("Gateway Installation file (WFM)", gw_path),
                ("Gateway file (NMS)",              nms_path),
            ] if not p]
            if missing:
                _m6_log("⚠  Please browse the following files first:")
                for m in missing: _m6_log(f"   • {m}")
                _m6_progress(0.0, "Files missing", ok=False)
                return

            # ── STEP 1  Load NMS Gateway ───────────────────────────────
            _m6_log("━" * 52)
            _m6_log("STEP 1  Loading Gateway file  (NMS)…")
            _m6_progress(0.08, "Loading NMS Gateway…")

            nms_df = _read(nms_path, want_cols=["node_id", "slno"])
            nms_df.columns = [c.strip() for c in nms_df.columns]
            nid_col = _find_col(nms_df, ["node_id", "Node_ID", "NodeID",
                                          "node id", "Node ID"])
            if not nid_col:
                _m6_log(f"  ERROR — 'node_id' column not found.")
                _m6_log(f"  Columns present: {list(nms_df.columns)[:8]}")
                _m6_progress(0.0, "Column error", ok=False); return

            nms_ids = set(nms_df[nid_col].astype(str).str.strip())
            _m6_log(f"  ✔  {len(nms_ids):,} unique node_id values in NMS Gateway")
            _m6_progress(0.18, f"NMS Gateway: {len(nms_ids):,}")

            # ── STEP 2  Load WFM Gateway Installation ──────────────────
            _m6_log("━" * 52)
            _m6_log("STEP 2  Loading Gateway Installation  (WFM)…")
            _m6_progress(0.28, "Loading Gateway Installation…")

            gw_df = _read(gw_path, want_cols=[
                "Gateway Serial Number",
                "Scan Gateway Serial Number",
                "Installation Date",
                "Geo Location for Installation",
                "Geo Location",
                "Circle Name",
                "Division Name",
                "Sub-Division Name",
            ])
            gw_df.columns = [c.strip() for c in gw_df.columns]

            gsn_col  = _find_col(gw_df, ["Gateway Serial Number",
                                           "Scan Gateway Serial Number"])
            inst_col = _find_col(gw_df, ["Installation Date",
                                          "Installation Date & Time"])
            geo_col  = _find_col(gw_df, ["Geo Location for Installation",
                                          "Geo Location", "GeoLocation",
                                          "geo_location"])
            cir_col  = _find_col(gw_df, ["Circle Name", "CircleName", "Circle"])
            div_col  = _find_col(gw_df, ["Division Name", "DivisionName", "Division"])
            sdv_col  = _find_col(gw_df, ["Sub-Division Name", "SubDivisionName",
                                          "Sub Division Name", "SubDivision"])

            if not gsn_col:
                _m6_log("  ERROR — 'Gateway Serial Number' column not found.")
                _m6_log(f"  Found: {list(gw_df.columns)[:10]}")
                _m6_progress(0.0, "Column error", ok=False); return

            _m6_log(f"  ✔  {len(gw_df):,} rows loaded from Gateway Installation")
            _m6_log(f"  Column — Gateway Serial Number: '{gsn_col}'")
            _m6_log(f"  Extra — Circle:{bool(cir_col)}  Div:{bool(div_col)}  SubDiv:{bool(sdv_col)}  Geo:{bool(geo_col)}")
            _m6_progress(0.42, f"Gateway Installation: {len(gw_df):,}")

            # ── STEP 3  Parse Geo → Latitude / Longitude ──────────────
            _m6_log("━" * 52)
            _m6_log("STEP 3  Parsing Geo Location → Latitude / Longitude…")

            gw_df["_gsn"] = gw_df[gsn_col].astype(str).str.strip()

            if geo_col:
                def _parse_geo(s):
                    try:
                        parts = str(s).strip().split(",")
                        return f"{float(parts[0].strip()):.7f}", \
                               f"{float(parts[1].strip()):.7f}"
                    except Exception:
                        return "", ""
                lats, lons = zip(*gw_df[geo_col].apply(_parse_geo))
                gw_df["Latitude"]  = list(lats)
                gw_df["Longitude"] = list(lons)
                _m6_log("  ✔  Latitude / Longitude parsed from Geo Location")
            else:
                gw_df["Latitude"]  = ""
                gw_df["Longitude"] = ""
                _m6_log("  ⚠  Geo Location not found — Lat/Lon will be blank")

            # ── STEP 4  Installation Date, Gap, Days ──────────────────
            _m6_log("━" * 52)
            _m6_log("STEP 4  Computing Installation Date, Gap & Aging…")
            _m6_progress(0.55, "Computing aging…")

            today = pd.Timestamp(datetime.now().date())

            def _parse_inst(s):
                s = str(s).strip()
                if not s or s.lower() in ("nan", "none", ""):
                    return pd.NaT
                for fmt in ("%d-%m-%Y, %H:%M", "%d-%m-%Y %H:%M",
                            "%d-%m-%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
                    try:
                        return pd.to_datetime(s, format=fmt)
                    except Exception:
                        pass
                try:
                    return pd.to_datetime(s, dayfirst=True)
                except Exception:
                    return pd.NaT

            gw_df["Installation Date"] = (
                gw_df[inst_col].apply(_parse_inst).dt.normalize()
                if inst_col else pd.NaT
            )

            def _gap(d):
                return None if pd.isna(d) else (today - d).days

            def _band(g):
                if g is None:   return "Unknown"
                if g <= 5:      return "0-5 days"
                if g <= 30:     return "6-30 days"
                if g <= 60:     return "31-60 days"
                if g <= 90:     return "61-90 days"
                return "90+ days"

            gw_df["Gap"]  = gw_df["Installation Date"].apply(_gap)
            gw_df["Days"] = gw_df["Gap"].apply(_band)
            _m6_log("  ✔  Aging columns added  (Installation Date / Gap / Days)")

            # ── STEP 5  VLOOKUP — keep #N/A ───────────────────────────
            _m6_log("━" * 52)
            _m6_log("STEP 5  VLOOKUP — Gateway Serial Number  vs  node_id…")
            _m6_log("        Keeping only gateways NOT FOUND  (#N/A)  =  Non Com")
            _m6_progress(0.68, "VLOOKUP…")

            found_mask  = gw_df["_gsn"].isin(nms_ids)
            found_count = int(found_mask.sum())
            never_df    = gw_df[~found_mask].copy().reset_index(drop=True)

            _m6_log(f"  Total Gateways (WFM)    : {len(gw_df):,}")
            _m6_log(f"  Found in NMS            : {found_count:,}")
            _m6_log(f"  NOT found  (#N/A)       : {len(never_df):,}  ← Non Com")

            # ── STEP 6  Build output columns ──────────────────────────
            _m6_log("━" * 52)
            _m6_log("STEP 6  Building output…")
            _m6_progress(0.80, "Building output columns…")

            never_df["Gateway Serial Number"] = never_df["_gsn"]
            never_df["Circle"]       = never_df[cir_col].astype(str).str.strip() if cir_col else ""
            never_df["Division"]     = never_df[div_col].astype(str).str.strip() if div_col else ""
            never_df["Sub-Division"] = never_df[sdv_col].astype(str).str.strip() if sdv_col else ""

            OUT_COLS = ["Gateway Serial Number",
                        "Installation Date", "Gap", "Days",
                        "Latitude", "Longitude",
                        "Circle", "Division", "Sub-Division"]
            never_out = never_df[[c for c in OUT_COLS if c in never_df.columns]].copy()

            # Aging breakdown
            aging_order = ["0-5 days", "6-30 days", "31-60 days",
                           "61-90 days", "90+ days", "Unknown"]
            aging_summary = (
                never_out.groupby("Days", sort=False)
                .size().reset_index(name="Count")
            )
            aging_summary["_ord"] = aging_summary["Days"].map(
                {v: i for i, v in enumerate(aging_order)})
            aging_summary = (aging_summary.sort_values("_ord")
                             .drop(columns="_ord"))

            _state["m6_results"] = {
                "never_out":     never_out,
                "aging_summary": aging_summary,
                "stats": dict(
                    gw_total    = len(gw_df),
                    nms_total   = len(nms_ids),
                    found       = found_count,
                    never       = len(never_df),
                    today_str   = today.strftime("%d-%m-%Y"),
                    gw_file     = os.path.basename(gw_path or "—"),
                    nms_file    = os.path.basename(nms_path or "—"),
                ),
            }

            _m6_set_stat("m6_stat_never", f"{len(never_df):,}")

            _m6_progress(1.0,
                f"Done  —  {len(never_df):,} never-communicated gateways")
            _m6_log("━" * 52)
            _m6_log(f"✅  Complete!  {len(never_df):,} Non Com gateways found")
            _m6_log("   Click  ▶  Download Report  to save the Excel workbook.")
            dpg.configure_item("btn_m6_dl", enabled=True)

        except Exception as e:
            _m6_log(f"ERROR: {e}\n{traceback.format_exc()}")
            _m6_progress(0.0, f"Error: {e}", ok=False)
        finally:
            dpg.configure_item("btn_m6_run", enabled=True,
                               label="  ▶  Run Analysis")

    threading.Thread(target=_go, daemon=True).start()


# =============================================================================
#  MODULE 6  —  EXCEL EXPORT
# =============================================================================
def download_m6_report():
    if not _state["m6_results"]:
        _m6_log("No results yet — run analysis first."); return

    dpg.configure_item("btn_m6_dl", enabled=False, label="  Saving…")
    _m6_progress(0.05, "Preparing Excel…")

    def _go():
        try:
            import xlsxwriter

            ts          = datetime.now().strftime("%Y%m%d_%H%M%S")
            out         = os.path.join(_get_out_dir(),
                                       f"Module8_NonCom_Gateway_{ts}.xlsx")
            never_out   = _state["m6_results"]["never_out"]
            aging_sum   = _state["m6_results"]["aging_summary"]
            stats       = _state["m6_results"]["stats"]

            wb = xlsxwriter.Workbook(out, {"constant_memory": True})

            def _fmt(**kw):
                base = dict(font_name="Calibri", font_size=10,
                            border=1, border_color="CBD5E0",
                            valign="vcenter", align="center")
                base.update(kw)
                return wb.add_format(base)

            HDR   = _fmt(bg_color="1A2744", font_color="FFFFFF", bold=True)
            WHITE = _fmt(bg_color="FFFFFF")
            ALT   = _fmt(bg_color="F0F4FA")
            LEFT  = _fmt(bg_color="FFFFFF", align="left")
            BOLD_L= _fmt(bg_color="FFFFFF", bold=True, align="left")
            BOLD  = _fmt(bg_color="FFFFFF", bold=True)
            WARN  = _fmt(bg_color="FED7AA", bold=True)
            SEC   = _fmt(bg_color="1A2744", font_color="FFFFFF",
                         bold=True, align="center")

            AGING_FMT = {
                "0-5 days":   _fmt(bg_color="DCFCE7"),
                "6-30 days":  _fmt(bg_color="FEF9C3"),
                "31-60 days": _fmt(bg_color="FED7AA"),
                "61-90 days": _fmt(bg_color="FECACA"),
                "90+ days":   _fmt(bg_color="FCA5A5"),
            }
            AGING_LEFT = {
                "0-5 days":   _fmt(bg_color="DCFCE7", align="left"),
                "6-30 days":  _fmt(bg_color="FEF9C3", align="left"),
                "31-60 days": _fmt(bg_color="FED7AA", align="left"),
                "61-90 days": _fmt(bg_color="FECACA", align="left"),
                "90+ days":   _fmt(bg_color="FCA5A5", align="left"),
            }

            COLS   = list(never_out.columns)
            WIDTHS = [24, 18, 10, 14, 14, 14, 18, 22, 22]
            while len(WIDTHS) < len(COLS):
                WIDTHS.append(16)

            def _hdr(ws, cols, widths):
                for ci, (col, w) in enumerate(zip(cols, widths)):
                    ws.write(0, ci, col, HDR)
                    ws.set_column(ci, ci, w)
                ws.freeze_panes(1, 0)
                ws.set_row(0, 20)

            def _dstr(d):
                if pd.isna(d) or d is None: return ""
                try: return d.strftime("%d-%m-%Y")
                except Exception: return ""

            def _gstr(g):
                if g is None or (isinstance(g, float) and pd.isna(g)) or g == "":
                    return ""
                try: return str(int(g))
                except Exception: return ""

            def _cstr(v):
                s = str(v) if v not in (None, "", "nan", "None", "NaT") else ""
                return s

            inst_idx = COLS.index("Installation Date") if "Installation Date" in COLS else -1
            gap_idx  = COLS.index("Gap")               if "Gap"               in COLS else -1
            days_idx = COLS.index("Days")              if "Days"              in COLS else -1

            def _write_rows(ws, df):
                for ri, row in enumerate(df.itertuples(index=False)):
                    days_val = _cstr(row[days_idx]) if days_idx >= 0 else ""
                    if days_val in AGING_FMT:
                        f = AGING_FMT[days_val]
                    else:
                        f = ALT if ri % 2 == 1 else WHITE
                    ws.set_row(ri + 1, 16)
                    for ci, v in enumerate(row):
                        if ci == inst_idx:
                            ws.write(ri + 1, ci, _dstr(v), f)
                        elif ci == gap_idx:
                            ws.write(ri + 1, ci, _gstr(v), f)
                        else:
                            ws.write(ri + 1, ci, _cstr(v), f)

            # ── Sheet 1 — Non Com Gateway ────────────────────────────
            _m6_progress(0.20, "Sheet 1: Non Com Gateway…")
            ws1 = wb.add_worksheet("Non Com Gateway")
            _hdr(ws1, COLS, WIDTHS)
            _write_rows(ws1, never_out)
            _m6_log(f"  ✔  Sheet 'Non Com Gateway' written: {len(never_out):,} rows")

            # ── Sheet 2 — Summary ─────────────────────────────────────
            _m6_progress(0.60, "Sheet 2: Summary…")
            ws2 = wb.add_worksheet("Summary")
            ws2.set_column(0, 0, 46)
            ws2.set_column(1, 1, 18)

            _r2 = [0]

            def sec_hdr(label):
                r = _r2[0]
                ws2.merge_range(r, 0, r, 1, label, SEC)
                ws2.set_row(r, 18); _r2[0] += 1

            def sec_row(label, val, fmt_l=LEFT, fmt_v=WHITE, bold=False):
                r = _r2[0]
                ws2.write(r, 0, label, BOLD_L if bold else fmt_l)
                ws2.write(r, 1, val,   BOLD   if bold else fmt_v)
                ws2.set_row(r, 16); _r2[0] += 1

            def blank():
                r = _r2[0]
                ws2.write(r, 0, "", WHITE); ws2.write(r, 1, "", WHITE)
                ws2.set_row(r, 8); _r2[0] += 1

            sec_hdr("Module 6  —  Never Communicated Gateways Report")
            sec_row("Report Generated",
                    datetime.now().strftime("%d %b %Y  %H:%M:%S"))
            sec_row("Gateway Installation File",    stats["gw_file"])
            sec_row("NMS Gateway File",              stats["nms_file"])
            sec_row("Analysis Date (TODAY)",         stats["today_str"])
            blank()

            sec_hdr("INPUT COUNTS")
            sec_row("Gateway Installation — total rows",         stats["gw_total"])
            sec_row("NMS Gateway — unique node_id values",       stats["nms_total"])
            blank()

            sec_hdr("VLOOKUP RESULT  (Gateway Serial Number  vs  node_id)")
            sec_row("Found in NMS  (communicated)",
                    stats["found"])
            sec_row("NOT found  (#N/A)  ←  Non Com",
                    stats["never"],
                    fmt_l=_fmt(bg_color="FED7AA", bold=True, align="left"),
                    fmt_v=WARN)
            blank()

            sec_hdr("AGING BREAKDOWN  (Non Com gateways)")
            for _, arow in aging_sum.iterrows():
                band  = arow["Days"]
                count = int(arow["Count"])
                fmt_l = AGING_LEFT.get(band, LEFT)
                fmt_v = AGING_FMT.get(band, WHITE)
                sec_row(f"  {band}", count, fmt_l=fmt_l, fmt_v=fmt_v)
            blank()

            sec_hdr("COLOUR LEGEND  (row colour = aging band)")
            legend = [
                ("Green   — 0–5 days",    "DCFCE7"),
                ("Yellow  — 6–30 days",   "FEF9C3"),
                ("Orange  — 31–60 days",  "FED7AA"),
                ("Pink    — 61–90 days",  "FECACA"),
                ("Red     — 90+ days",    "FCA5A5"),
            ]
            for label, hex_c in legend:
                r = _r2[0]
                ws2.write(r, 0, label, _fmt(bg_color=hex_c, align="left"))
                ws2.write(r, 1, "",    _fmt(bg_color=hex_c))
                ws2.set_row(r, 16); _r2[0] += 1

            _m6_progress(0.95, "Saving…")
            wb.close()
            _m6_progress(1.0, f"Saved: {os.path.basename(out)}")
            _m6_log(f"\n💾  Report saved →\n   {out}")
            _m6_log(f"\n   Sheets: "
                    f"Non Com Gateway ({stats['never']:,})  |  Summary")

        except Exception as e:
            _m6_log(f"Save error: {e}\n{traceback.format_exc()}")
            _m6_progress(0.0, f"Error: {e}", ok=False)
        finally:
            dpg.configure_item("btn_m6_dl", enabled=True,
                               label="  ⬇  Download Report")

    threading.Thread(target=_go, daemon=True).start()


# =============================================================================
#  MODULE 7  —  SMART NIC NEVER COMMUNICATED
# =============================================================================
# Inputs  : WFM — Smart NIC Activity  (CSV/Excel)
#           NMS — Gateway file        (CSV/Excel  ·  sub_id column)
# Logic   : VLOOKUP  "New Meter Serial No"  (Smart NIC Activity)
#                  vs "sub_id"              (Gateway / NMS)
#           Not found (#N/A) → Smart NIC Never Communicated
# Output  : SmartNIC_NonCom_Report_<ts>.xlsx
#             Sheet "Non Com SmartNIC" — filtered rows + aging
#             Sheet "Summary"            — counts + aging breakdown

def _m7_log(msg: str):
    try:
        prev = dpg.get_value("log_m7_box")
        dpg.set_value("log_m7_box", prev + msg + "\n")
        dpg.set_y_scroll("log_m7_scroll", dpg.get_y_scroll_max("log_m7_scroll"))
    except Exception:
        pass

def _m7_progress(v: float, msg: str = "", ok: bool = True):
    try:
        dpg.set_value("prog_m7_bar", v)
        dpg.configure_item("prog_m7_bar", overlay=f"{int(v*100)}%  {msg}")
        col = GREEN if v >= 1.0 else (RED if not ok else AMBER)
        dpg.set_value("prog_m7_lbl", f"  {msg}")
        dpg.configure_item("prog_m7_lbl", color=col)
    except Exception:
        pass

def _m7_set_stat(tag, val):
    try: dpg.set_value(tag, str(val))
    except Exception: pass


# =============================================================================
#  MODULE 7  —  ANALYSIS
# =============================================================================
def run_m7_analysis():
    dpg.configure_item("btn_m7_run", enabled=False, label="  Processing…")
    dpg.configure_item("btn_m7_dl",  enabled=False)
    dpg.set_value("log_m7_box", "")
    _m7_progress(0.0, "Starting…")

    def _go():
        try:
            nic_path = _state["m7_nic_path"]
            gw_path  = _state["m7_gw_path"]

            missing = [n for n, p in
                       [("Smart NIC Activity file", nic_path),
                        ("NMS Gateway file",         gw_path)] if not p]
            if missing:
                _m7_log("⚠  Please browse the following files first:")
                for m in missing: _m7_log(f"   • {m}")
                _m7_progress(0.0, "Files missing", ok=False); return

            # ── STEP 1  Load NMS Gateway  (sub_id column) ─────────────────
            _m7_log("━" * 52)
            _m7_log("STEP 1  Loading NMS Gateway file…")
            _m7_progress(0.08, "Loading Gateway file…")

            gw_df = _read(gw_path)
            gw_df.columns = [c.strip() for c in gw_df.columns]
            gw_sub = _find_col(gw_df, ["sub_id", "SubId", "SUB_ID"])
            if not gw_sub:
                _m7_log("  ERROR — 'sub_id' column not found in Gateway file.")
                _m7_log(f"  Columns present: {list(gw_df.columns)[:10]}")
                _m7_progress(0.0, "Column error", ok=False); return

            sub_ids = set(gw_df[gw_sub].astype(str).str.strip())
            _m7_log(f"  ✔  {len(sub_ids):,} unique sub_id values in Gateway file")
            _m7_progress(0.20, f"Gateway loaded: {len(sub_ids):,} sub_ids")

            # ── STEP 2  Load Smart NIC Activity ───────────────────────────
            _m7_log("━" * 52)
            _m7_log("STEP 2  Loading Smart NIC Activity  (WFM)…")
            _m7_progress(0.28, "Loading Smart NIC Activity…")

            nic_df = _read(nic_path,
                           want_cols=["New Meter Serial No",
                                      "Installation Date & Time",
                                      "Geo Location",
                                      "Circle Name",
                                      "Division Name",
                                      "Sub-Division Name"])
            nic_df.columns = [c.strip() for c in nic_df.columns]

            nic_mid  = _find_col(nic_df, ["New Meter Serial No",
                                           "Scan New Meter Serial No",
                                           "Meter Serial No"])
            nic_inst = _find_col(nic_df, ["Installation Date & Time",
                                           "Installation Date"])
            nic_geo  = _find_col(nic_df, ["Geo Location", "GeoLocation"])
            nic_cir  = _find_col(nic_df, ["Circle Name",  "CircleName",  "Circle"])
            nic_div  = _find_col(nic_df, ["Division Name", "DivisionName", "Division"])
            nic_sdiv = _find_col(nic_df, ["Sub-Division Name", "SubDivisionName",
                                           "Sub Division Name", "SubDivision"])

            if not nic_mid:
                _m7_log("  ERROR — 'New Meter Serial No' column not found in Smart NIC Activity file.")
                _m7_log(f"  Columns present: {list(nic_df.columns)[:10]}")
                _m7_progress(0.0, "Column error", ok=False); return

            _m7_log(f"  ✔  {len(nic_df):,} rows loaded from Smart NIC Activity")
            if nic_inst:
                _m7_progress(0.50, f"Smart NIC Activity: {len(nic_df):,} rows")

            # ── STEP 3  VLOOKUP — New Meter Serial No vs sub_id ───────────
            _m7_log("━" * 52)
            _m7_log("STEP 3  VLOOKUP — New Meter Serial No vs Gateway sub_id…")
            _m7_log("        Found in sub_id  → Communicated (excluded)")
            _m7_log("        NOT found (#N/A) → Smart NIC Never Communicated")
            _m7_progress(0.60, "VLOOKUP…")

            nic_df["_mid_clean"] = nic_df[nic_mid].astype(str).str.strip()
            never_mask = ~nic_df["_mid_clean"].isin(sub_ids)
            never_df   = nic_df[never_mask].copy()

            n_total  = len(nic_df)
            n_never  = len(never_df)
            n_found  = n_total - n_never
            _m7_log(f"  Total Smart NIC Activity meters : {n_total:,}")
            _m7_log(f"  Found in Gateway (communicated) : {n_found:,}")
            _m7_log(f"  Never Communicated (#N/A)       : {n_never:,}")
            _m7_progress(0.72, f"Non Com: {n_never:,}")

            # ── STEP 4  Build output dataframe ────────────────────────────
            _m7_log("━" * 52)
            _m7_log("STEP 4  Building output columns…")
            _m7_progress(0.78, "Building output…")

            today = pd.Timestamp.today().normalize()

            out = pd.DataFrame()
            out["New Meter Serial No"] = never_df["_mid_clean"].values

            # Installation Date
            if nic_inst:
                raw_inst = never_df[nic_inst].astype(str).str.strip()
                # Normalise: strip trailing ", HH:MM" or " HH:MM" so both
                # "01-06-2026, 12:00" and "01-06-2026 12:00" become "01-06-2026"
                clean_inst = raw_inst.str.replace(
                    r',?\s+\d{1,2}:\d{2}(:\d{2})?$', '', regex=True
                ).str.strip()
                # reset_index critical: never_df has non-contiguous index
                # (e.g. 3461-3532); out starts at 0, misalign = all NaN
                inst_dt = pd.to_datetime(clean_inst, dayfirst=True, errors="coerce")
                inst_dt_vals = inst_dt.reset_index(drop=True)
                out["Installation Date"] = inst_dt_vals.dt.strftime("%d-%m-%Y").fillna("")
                gap_days = (today - inst_dt_vals).dt.days
                out["Gap"]  = gap_days.where(gap_days.notna(), other=pd.NA).astype("Int64").astype(str).replace("<NA>", "")
                out["Days"] = gap_days.apply(lambda x: (
                    "0-5"   if pd.notna(x) and x <=  5 else
                    "6-30"  if pd.notna(x) and x <= 30 else
                    "31-60" if pd.notna(x) and x <= 60 else
                    "61-90" if pd.notna(x) and x <= 90 else
                    "90+"   if pd.notna(x)             else ""
                ))
                out["Aging"] = gap_days.apply(lambda x: (
                    "Fresh"        if pd.notna(x) and x <=  5 else
                    "Recent"       if pd.notna(x) and x <= 30 else
                    "Moderate"     if pd.notna(x) and x <= 60 else
                    "Old"          if pd.notna(x) and x <= 90 else
                    "Critical"     if pd.notna(x)             else ""
                ))
            else:
                out["Installation Date"] = ""
                out["Gap"]   = ""
                out["Days"]  = ""
                out["Aging"] = ""
                gap_days = None

            # Geo Location → Latitude / Longitude
            if nic_geo:
                def _parse_geo(s):
                    s = str(s).strip()
                    if not s or s.lower() in ("nan", "none", ""):
                        return pd.Series({"Latitude": "", "Longitude": ""})
                    parts = [p.strip() for p in s.split(",")]
                    try:
                        lat = f"{float(parts[0]):.7f}" if len(parts) >= 1 else ""
                        lon = f"{float(parts[1]):.7f}" if len(parts) >= 2 else ""
                    except (ValueError, IndexError):
                        lat, lon = "", ""
                    return pd.Series({"Latitude": lat, "Longitude": lon})

                geo_parsed = never_df[nic_geo].apply(_parse_geo)
                out["Latitude"]  = geo_parsed["Latitude"].values
                out["Longitude"] = geo_parsed["Longitude"].values
            else:
                out["Latitude"]  = ""
                out["Longitude"] = ""

            out["Circle Name"]       = never_df[nic_cir].astype(str).str.strip().values  if nic_cir  else ""
            out["Division Name"]     = never_df[nic_div].astype(str).str.strip().values  if nic_div  else ""
            out["Sub-Division Name"] = never_df[nic_sdiv].astype(str).str.strip().values if nic_sdiv else ""

            _m7_progress(0.88, "Output ready…")

            # ── Aging bands for summary ────────────────────────────────────
            if gap_days is not None:
                gd = gap_days  # already 0-based after reset_index
                age_counts = {
                    "0-5 days":   int((gd <=  5).sum()),
                    "6-30 days":  int(((gd > 5)  & (gd <= 30)).sum()),
                    "31-60 days": int(((gd > 30) & (gd <= 60)).sum()),
                    "61-90 days": int(((gd > 60) & (gd <= 90)).sum()),
                    "90+ days":   int((gd > 90).sum()),
                    "No Date":    int(gd.isna().sum()),
                }
            else:
                age_counts = {}

            _state["m7_results"] = {
                "out_df":     out,
                "n_total":    n_total,
                "n_never":    n_never,
                "n_found":    n_found,
                "age_counts": age_counts,
            }

            _m7_set_stat("m7_stat_total",  f"{n_total:,}")
            _m7_set_stat("m7_stat_never",  f"{n_never:,}")
            _m7_set_stat("m7_stat_found",  f"{n_found:,}")

            _m7_progress(1.0, f"Done  —  Non Com SmartNIC: {n_never:,}")
            _m7_log("━" * 52)
            _m7_log("✅  Complete!")
            _m7_log(f"   Total Smart NIC Activity  : {n_total:,}")
            _m7_log(f"   Communicated (found)      : {n_found:,}")
            _m7_log(f"   Never Communicated        : {n_never:,}")
            _m7_log("   Click  ⬇  Download Report  to save the Excel workbook.")
            dpg.configure_item("btn_m7_dl", enabled=True)

        except Exception as e:
            _m7_log(f"ERROR: {e}\n{traceback.format_exc()}")
            _m7_progress(0.0, f"Error: {e}", ok=False)
        finally:
            dpg.configure_item("btn_m7_run", enabled=True, label="  ▶  Run Analysis")

    threading.Thread(target=_go, daemon=True).start()


# =============================================================================
#  MODULE 7  —  EXCEL EXPORT
# =============================================================================
def download_m7_report():
    if not _state["m7_results"]:
        _m7_log("No results yet — run analysis first."); return

    dpg.configure_item("btn_m7_dl", enabled=False, label="  Saving…")
    _m7_progress(0.05, "Preparing Excel…")

    def _go():
        try:
            import openpyxl
            from openpyxl.styles import (PatternFill, Font, Alignment,
                                          Border, Side)
            from openpyxl.utils import get_column_letter

            out_df     = _state["m7_results"]["out_df"]
            n_total    = _state["m7_results"]["n_total"]
            n_never    = _state["m7_results"]["n_never"]
            n_found    = _state["m7_results"]["n_found"]
            age_counts = _state["m7_results"]["age_counts"]

            ts  = datetime.now().strftime("%Y%m%d_%H%M%S")
            out = os.path.join(_get_out_dir(),
                               f"SmartNIC_NonCom_Report_{ts}.xlsx")

            wb = openpyxl.Workbook()

            # ── colour fills ──────────────────────────────────────────────
            FILL_HDR   = PatternFill("solid", fgColor="2D4A8A")
            FILL_GREEN = PatternFill("solid", fgColor="C8F0D8")
            FILL_YEL   = PatternFill("solid", fgColor="FFF3CC")
            FILL_ORG   = PatternFill("solid", fgColor="FFE0B2")
            FILL_PINK  = PatternFill("solid", fgColor="FFD0DC")
            FILL_RED   = PatternFill("solid", fgColor="FFBDBD")
            FILL_NONE  = PatternFill("solid", fgColor="F4F6FB")

            FONT_HDR   = Font(bold=True, color="FFFFFF", size=10)
            FONT_DATA  = Font(color="1A1C2E", size=9)
            FONT_TITLE = Font(bold=True, color="2D4A8A", size=12)
            THIN       = Side(style="thin", color="262C44")
            BRD        = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
            ALIGN_C    = Alignment(horizontal="center", vertical="center")
            ALIGN_L    = Alignment(horizontal="left",   vertical="center")

            def _age_fill(days_band):
                return {
                    "0-5":   FILL_GREEN,
                    "6-30":  FILL_YEL,
                    "31-60": FILL_ORG,
                    "61-90": FILL_PINK,
                    "90+":   FILL_RED,
                }.get(days_band, FILL_NONE)

            # ── Sheet 1 — Non Com SmartNIC ──────────────────────────────
            _m7_progress(0.20, "Sheet 1: Non Com SmartNIC…")
            ws1 = wb.active
            ws1.title = "Non Com SmartNIC"

            cols = ["New Meter Serial No", "Installation Date", "Gap", "Days",
                    "Aging", "Latitude", "Longitude",
                    "Circle Name", "Division Name", "Sub-Division Name"]

            # Header row
            ws1.row_dimensions[1].height = 22
            for ci, col in enumerate(cols, 1):
                cell = ws1.cell(row=1, column=ci, value=col)
                cell.fill      = FILL_HDR
                cell.font      = FONT_HDR
                cell.alignment = ALIGN_C
                cell.border    = BRD

            # Data rows
            rows_data = out_df[cols].values.tolist()
            for ri, row_vals in enumerate(rows_data, 2):
                days_band = str(row_vals[3])  # "Days" column
                fill = _age_fill(days_band)
                for ci, val in enumerate(row_vals, 1):
                    cell = ws1.cell(row=ri, column=ci, value=val)
                    cell.fill      = fill
                    cell.font      = FONT_DATA
                    cell.alignment = ALIGN_L
                    cell.border    = BRD

            # Column widths
            col_widths = [24, 18, 8, 8, 12, 14, 14, 20, 22, 24]
            for ci, w in enumerate(col_widths, 1):
                ws1.column_dimensions[get_column_letter(ci)].width = w

            _m7_log(f"  ✔  Sheet 1 (Non Com SmartNIC) written: {len(out_df):,} rows")

            # ── Sheet 2 — Summary ─────────────────────────────────────────
            _m7_progress(0.75, "Sheet 2: Summary…")
            ws2 = wb.create_sheet("Summary")

            def shdr(txt):
                ws2.append([txt])
                r = ws2.max_row
                c = ws2.cell(row=r, column=1)
                c.font      = FONT_TITLE
                c.fill      = FILL_HDR
                c.alignment = ALIGN_L
                c.border    = BRD
                ws2.merge_cells(start_row=r, start_column=1,
                                end_row=r, end_column=3)

            def srow(label, val, bold=False):
                ws2.append([label, "", str(val)])
                r = ws2.max_row
                for ci in (1, 2, 3):
                    cell = ws2.cell(row=r, column=ci)
                    cell.fill      = FILL_NONE
                    cell.font      = Font(bold=bold, color="1A1C2E", size=9)
                    cell.alignment = ALIGN_L
                    cell.border    = BRD

            shdr("Module 7  —  Smart NIC Never Communicated Report")
            ws2.append([])
            srow("Generated",    datetime.now().strftime("%d-%m-%Y %H:%M:%S"))
            srow("Smart NIC Activity file",
                 os.path.basename(_state["m7_nic_path"] or "—"))
            srow("NMS Gateway file",
                 os.path.basename(_state["m7_gw_path"]  or "—"))
            ws2.append([])
            shdr("Counts")
            srow("Total Smart NIC Activity meters", n_total, bold=True)
            srow("Communicated (found in Gateway)", n_found)
            srow("Never Communicated (#N/A)",       n_never, bold=True)
            ws2.append([])
            if age_counts:
                shdr("Aging Breakdown  (Never Communicated)")
                for band, cnt in age_counts.items():
                    srow(band, cnt)
            ws2.append([])
            shdr("Row Colour Legend")
            legend = [
                ("Green",  "0–5 days"),
                ("Yellow", "6–30 days"),
                ("Orange", "31–60 days"),
                ("Pink",   "61–90 days"),
                ("Red",    "90+ days"),
            ]
            for colour, meaning in legend:
                srow(f"{colour}  →  {meaning}", "")

            ws2.column_dimensions["A"].width = 40
            ws2.column_dimensions["B"].width = 5
            ws2.column_dimensions["C"].width = 20

            _m7_progress(0.95, "Saving…")
            wb.save(out)
            _m7_progress(1.0, f"Saved: {os.path.basename(out)}")
            _m7_log(f"\n💾  Report saved →\n   {out}")
            _m7_log(f"\n   Sheet 1: Non Com SmartNIC  ({n_never:,} rows)"
                    f"\n   Sheet 2: Summary")

        except Exception as e:
            _m7_log(f"Save error: {e}\n{traceback.format_exc()}")
            _m7_progress(0.0, f"Error: {e}", ok=False)
        finally:
            dpg.configure_item("btn_m7_dl", enabled=True,
                               label="  ⬇  Download Report")

    threading.Thread(target=_go, daemon=True).start()


# =============================================================================
#  THEMES
# =============================================================================
def _themes():
    with dpg.theme() as g:
        with dpg.theme_component(dpg.mvAll):
            dpg.add_theme_color(dpg.mvThemeCol_WindowBg,        BG)
            dpg.add_theme_color(dpg.mvThemeCol_ChildBg,         SURF)
            dpg.add_theme_color(dpg.mvThemeCol_PopupBg,         SURF)
            dpg.add_theme_color(dpg.mvThemeCol_FrameBg,         SURF2)
            dpg.add_theme_color(dpg.mvThemeCol_FrameBgHovered,  SURF3)
            dpg.add_theme_color(dpg.mvThemeCol_FrameBgActive,   (200, 208, 228, 255))
            dpg.add_theme_color(dpg.mvThemeCol_Border,          BORDER)
            dpg.add_theme_color(dpg.mvThemeCol_Separator,       BORDER)
            dpg.add_theme_color(dpg.mvThemeCol_Text,            TEXT)
            dpg.add_theme_color(dpg.mvThemeCol_TextDisabled,    MUTED)
            dpg.add_theme_color(dpg.mvThemeCol_Button,          SURF2)
            dpg.add_theme_color(dpg.mvThemeCol_ButtonHovered,   SURF3)
            dpg.add_theme_color(dpg.mvThemeCol_ButtonActive,    (200, 208, 228, 255))
            dpg.add_theme_color(dpg.mvThemeCol_Header,          SURF3)
            dpg.add_theme_color(dpg.mvThemeCol_HeaderHovered,   (190, 210, 240, 255))
            dpg.add_theme_color(dpg.mvThemeCol_TitleBg,         SURF2)
            dpg.add_theme_color(dpg.mvThemeCol_TitleBgActive,   SURF3)
            dpg.add_theme_color(dpg.mvThemeCol_Tab,             SURF2)
            dpg.add_theme_color(dpg.mvThemeCol_TabHovered,      (190, 210, 240, 255))
            dpg.add_theme_color(dpg.mvThemeCol_TabActive,       (170, 200, 240, 255))
            dpg.add_theme_color(dpg.mvThemeCol_ScrollbarBg,     BG)
            dpg.add_theme_color(dpg.mvThemeCol_ScrollbarGrab,   SURF3)
            dpg.add_theme_color(dpg.mvThemeCol_TableHeaderBg,   SURF3)
            dpg.add_theme_color(dpg.mvThemeCol_TableBorderLight,BORDER)
            dpg.add_theme_style(dpg.mvStyleVar_WindowRounding,  0)
            dpg.add_theme_style(dpg.mvStyleVar_ChildRounding,   4)
            dpg.add_theme_style(dpg.mvStyleVar_FrameRounding,   4)
            dpg.add_theme_style(dpg.mvStyleVar_TabRounding,     4)
            dpg.add_theme_style(dpg.mvStyleVar_WindowPadding,   14, 10)
            dpg.add_theme_style(dpg.mvStyleVar_FramePadding,     8,  5)
            dpg.add_theme_style(dpg.mvStyleVar_ItemSpacing,      8,  6)
            dpg.add_theme_style(dpg.mvStyleVar_ScrollbarSize,    7)

    with dpg.theme() as th_amber:
        with dpg.theme_component(dpg.mvButton):
            dpg.add_theme_color(dpg.mvThemeCol_Button,       AMBER)
            dpg.add_theme_color(dpg.mvThemeCol_ButtonHovered,AMBER2)
            dpg.add_theme_color(dpg.mvThemeCol_ButtonActive, (170, 70, 0, 255))
            dpg.add_theme_color(dpg.mvThemeCol_Text,         WHITE)

    with dpg.theme() as th_green:
        with dpg.theme_component(dpg.mvButton):
            dpg.add_theme_color(dpg.mvThemeCol_Button,       GREEN_BG)
            dpg.add_theme_color(dpg.mvThemeCol_ButtonHovered,(180, 230, 200, 255))
            dpg.add_theme_color(dpg.mvThemeCol_ButtonActive, (160, 215, 185, 255))
            dpg.add_theme_color(dpg.mvThemeCol_Text,         GREEN)

    with dpg.theme() as th_prog:
        with dpg.theme_component(dpg.mvProgressBar):
            dpg.add_theme_color(dpg.mvThemeCol_PlotHistogram,AMBER)
            dpg.add_theme_color(dpg.mvThemeCol_FrameBg,      SURF2)

    with dpg.theme() as th_browse:
        with dpg.theme_component(dpg.mvButton):
            dpg.add_theme_color(dpg.mvThemeCol_Button,       SURF3)
            dpg.add_theme_color(dpg.mvThemeCol_ButtonHovered,(200, 210, 232, 255))
            dpg.add_theme_color(dpg.mvThemeCol_ButtonActive, (185, 198, 222, 255))
            dpg.add_theme_color(dpg.mvThemeCol_Text,         AMBER)

    return g, th_amber, th_green, th_prog, th_browse


# =============================================================================
#  CALLBACK FACTORY  (avoids closure capture bugs inside loops/nested fns)
# =============================================================================
def _make_browse_cb(slot, title):
    """Returns a DPG-safe callback: captures slot+title at definition time."""
    def _cb(sender=None, app_data=None, user_data=None):
        _browse(slot, f"Select  {title}")
    return _cb


def _make_thread_cb(target_fn):
    """Returns a DPG-safe callback that launches target_fn in a daemon thread."""
    def _cb(sender=None, app_data=None, user_data=None):
        threading.Thread(target=target_fn, daemon=True).start()
    return _cb


# =============================================================================
#  BUILD UI
# =============================================================================
def build():
    dpg.create_context()
    dpg.create_viewport(
        title="non_never_un_bot  |  Meter Analysis Tool",
        width=1100, height=740, min_width=820, min_height=580,
    )
    dpg.setup_dearpygui()
    g, th_amber, th_green, th_prog, th_browse = _themes()
    dpg.bind_theme(g)

    # optional font
    with dpg.font_registry():
        try:
            import matplotlib
            fp = os.path.join(os.path.dirname(matplotlib.__file__),
                              "mpl-data","fonts","ttf","DejaVuSans.ttf")
            if os.path.exists(fp):
                dpg.bind_font(dpg.add_font(fp, 14))
        except Exception:
            pass

    with dpg.window(tag="root", no_title_bar=True, no_move=True,
                    no_resize=True, no_scrollbar=True):

        # ── app header ────────────────────────────────────────────────────
        dpg.add_spacer(height=2)
        with dpg.group(horizontal=True):
            dpg.add_text("◈", color=AMBER)
            dpg.add_spacer(width=5)
            dpg.add_text("non_never_un_bot", color=WHITE)
            dpg.add_spacer(width=6)
            dpg.add_text("·  Meter Analysis Tool", color=MUTED)
        dpg.add_separator()
        dpg.add_spacer(height=4)

        # ── output folder selector ────────────────────────────────────────
        with dpg.child_window(height=36, border=True):
            with dpg.group(horizontal=True):
                dpg.add_spacer(width=6)
                dpg.add_text("Output Folder :", color=AMBER)
                dpg.add_spacer(width=6)
                dpg.add_text(
                    f"  {SCRIPT_DIR}  (default — same as script)",
                    tag="lbl_out_dir", color=MUTED,
                )
                dpg.add_spacer(width=10)
                dpg.add_button(
                    label="  Browse…",
                    width=110, height=22,
                    callback=lambda: threading.Thread(
                        target=_browse_output, daemon=True).start(),
                )
                dpg.bind_item_theme(dpg.last_item(), th_browse)
        dpg.add_spacer(height=4)

        with dpg.tab_bar():

            # =============================================================
            #  TAB — Module 1
            # =============================================================
            with dpg.tab(label="  Module 1  —  Never Communicated  "):
                dpg.add_spacer(height=8)

                # desc strip
                with dpg.child_window(height=34, border=False):
                    with dpg.group(horizontal=True):
                        dpg.add_text("│", color=AMBER)
                        dpg.add_spacer(width=5)
                        dpg.add_text(
                            "WC + DT meters  ▸  VLOOKUP vs Communication Ever  "
                            "▸  keep #N/A  ▸  split GPRS / RF  ▸  Excel report",
                            color=LABEL,
                        )

                dpg.add_spacer(height=8)

                # ── 3 file cards in a table ───────────────────────────────
                def card(lbl_tag, head, sub, slot, btn, theme):
                    with dpg.child_window(height=95, border=True):
                        dpg.add_spacer(height=5)
                        dpg.add_text(head, color=AMBER, indent=8)
                        dpg.add_text(sub,  color=MUTED,  indent=8)
                        dpg.add_text("No file selected", tag=lbl_tag,
                                     color=MUTED, indent=8)
                        dpg.add_spacer(height=4)
                        dpg.add_button(
                            label=f"  Browse {btn}",
                            width=-8, height=26, indent=6,
                            callback=_make_browse_cb(slot, btn),
                        )
                        dpg.bind_item_theme(dpg.last_item(), theme)

                with dpg.table(header_row=False, borders_innerV=True,
                               policy=dpg.mvTable_SizingStretchSame):
                    dpg.add_table_column()
                    dpg.add_table_column()
                    dpg.add_table_column()
                    with dpg.table_row():
                        with dpg.table_cell():
                            card("lbl_wc",
                                 "WFM  —  WC Consumer Installation",
                                 "CSV / Excel   ·   Scan New Meter Serial No  +  Communication Type",
                                 "wc", "WC Consumer File", th_browse)
                        with dpg.table_cell():
                            card("lbl_dt",
                                 "WFM  —  DT Meter Installation",
                                 "CSV / Excel   ·   Scan New Meter Serial No  +  Communication Type",
                                 "dt", "DT Meter File", th_browse)
                        with dpg.table_cell():
                            card("lbl_ce",
                                 "HES  —  Communication Ever",
                                 "CSV / Excel   ·   Meter Number column",
                                 "ce", "Comm Ever File", th_browse)

                dpg.add_spacer(height=10)

                # ── action buttons ────────────────────────────────────────
                with dpg.group(horizontal=True):
                    dpg.add_button(tag="btn_run",
                                   label="  ▶  Run Analysis",
                                   width=230, height=38,
                                   callback=_make_thread_cb(run_analysis))
                    dpg.bind_item_theme("btn_run", th_amber)
                    dpg.add_spacer(width=12)
                    dpg.add_button(tag="btn_dl",
                                   label="  ⬇  Download Report",
                                   width=230, height=38,
                                   enabled=False,
                                   callback=_make_thread_cb(download_report))
                    dpg.bind_item_theme("btn_dl", th_green)

                dpg.add_spacer(height=6)

                # ── progress ──────────────────────────────────────────────
                dpg.add_progress_bar(tag="prog_bar", default_value=0.0,
                                     width=-1, height=16, overlay="")
                dpg.bind_item_theme("prog_bar", th_prog)
                dpg.add_text("  Idle — browse files then click  ▶  Run Analysis",
                             tag="prog_lbl", color=MUTED)

                dpg.add_spacer(height=8)

                # ── stat cards ────────────────────────────────────────────
                with dpg.group(horizontal=True):
                    for tag, lbl, col in [
                        ("stat_total", "Never Communicated", AMBER),
                        ("stat_gprs",  "GPRS",  BLUE),
                        ("stat_rf",    "RF",    GREEN),
                        ("stat_wc",    "WC #NA", MUTED),
                        ("stat_dt",    "DT #NA", MUTED),
                    ]:
                        with dpg.child_window(width=170, height=54, border=True):
                            dpg.add_spacer(height=4)
                            dpg.add_text("—", tag=tag, color=col, indent=10)
                            dpg.add_text(lbl, color=MUTED, indent=10)

                dpg.add_spacer(height=8)

                # ── log window ────────────────────────────────────────────
                with dpg.child_window(height=-1, tag="log_scroll",
                                      border=False):
                    dpg.add_input_text(
                        tag="log_box", multiline=True, readonly=True,
                        width=-1, height=-1,
                        default_value=(
                            "Ready.\n\n"
                            "  HOW TO USE\n"
                            "  ──────────────────────────────────────\n"
                            "  1.  Browse WC Consumer Installation file    (WFM)\n"
                            "  2.  Browse DT Meter Installation file       (WFM)\n"
                            "  3.  Browse Communication Ever file          (HES)\n"
                            "  4.  Click  ▶  Run Analysis\n"
                            "  5.  Click  ⬇  Download Report  to save Excel\n\n"
                            "  OUTPUT WORKBOOK SHEETS\n"
                            "  ──────────────────────────────────────\n"
                            "  • Never Communicated  — all #N/A meters  "
                            "(Meter ID + Communication Type)\n"
                            "  • GPRS                — GPRS-only subset\n"
                            "  • RF                  — RF-only subset\n"
                            "  • Summary             — counts & source breakdown\n"
                        ),
                    )

            # =============================================================
            #  TAB — Module 2
            # =============================================================
            with dpg.tab(label="  Module 2  —  Never-Com RF False Activation  "):
                dpg.add_spacer(height=8)

                # desc strip
                with dpg.child_window(height=34, border=False):
                    with dpg.group(horizontal=True):
                        dpg.add_text("│", color=AMBER)
                        dpg.add_spacer(width=5)
                        dpg.add_text(
                            "RF: VLOOKUP vs Non-Com-Ever  ▸  All Activation Statuses  ▸  VLOOKUP vs NMS  ▸  Excel report  "
                            "GPRS: VLOOKUP vs Non-Com-Ever  ▸  All Activation Statuses  (no NMS)",  
                            color=LABEL,
                        )

                dpg.add_spacer(height=8)

                # ── 3 file cards ──────────────────────────────────────────
                def m2_card(lbl_tag, head, sub, slot, btn):
                    with dpg.child_window(height=95, border=True):
                        dpg.add_spacer(height=5)
                        dpg.add_text(head, color=AMBER, indent=8)
                        dpg.add_text(sub,  color=MUTED,  indent=8)
                        dpg.add_text("No file selected", tag=lbl_tag,
                                     color=MUTED, indent=8)
                        dpg.add_spacer(height=4)
                        dpg.add_button(
                            label=f"  Browse {btn}",
                            width=-8, height=26, indent=6,
                            callback=_make_browse_cb(slot, btn),
                        )
                        dpg.bind_item_theme(dpg.last_item(), th_browse)

                with dpg.table(header_row=False, borders_innerV=True,
                               policy=dpg.mvTable_SizingStretchSame):
                    dpg.add_table_column()
                    dpg.add_table_column()
                    dpg.add_table_column()
                    with dpg.table_row():
                        with dpg.table_cell():
                            m2_card("lbl_m2_rf",
                                    "Module 1 Output  —  RF sheet",
                                    "xlsx  ·  Meter ID  (RF sheet from Module 1 report)",
                                    "m2_rf", "Module 1 RF File")
                        with dpg.table_cell():
                            m2_card("lbl_m2_nc",
                                    "HES  —  Non-Com-Ever",
                                    "CSV / Excel  ·  Meter ID  +  Activation Status",
                                    "m2_nc", "Non-Com-Ever File")
                        with dpg.table_cell():
                            m2_card("lbl_m2_nms",
                                    "NMS  —  Meter(in) / Nodes",
                                    "CSV / Excel  ·  Device Id  (= Meter ID)",
                                    "m2_nms", "NMS Meter(in) File")

                dpg.add_spacer(height=10)

                # ── action buttons ────────────────────────────────────────
                with dpg.group(horizontal=True):
                    dpg.add_button(tag="btn_m2_run",
                                   label="  ▶  Run Analysis",
                                   width=230, height=38,
                                   callback=_make_thread_cb(run_m2_analysis))
                    dpg.bind_item_theme("btn_m2_run", th_amber)
                    dpg.add_spacer(width=12)
                    dpg.add_button(tag="btn_m2_dl",
                                   label="  ⬇  Download Report",
                                   width=230, height=38,
                                   enabled=False,
                                   callback=_make_thread_cb(download_m2_report))
                    dpg.bind_item_theme("btn_m2_dl", th_green)

                dpg.add_spacer(height=6)

                # ── progress ──────────────────────────────────────────────
                dpg.add_progress_bar(tag="prog_m2_bar", default_value=0.0,
                                     width=-1, height=16, overlay="")
                dpg.bind_item_theme("prog_m2_bar", th_prog)
                dpg.add_text("  Idle — browse files then click  ▶  Run Analysis",
                             tag="prog_m2_lbl", color=MUTED)

                dpg.add_spacer(height=8)

                # ── stat cards ────────────────────────────────────────────
                with dpg.group(horizontal=True):
                    for tag, lbl, col in [
                        ("m2_stat_rf_false",   "RF  False Activation",   RED),
                        ("m2_stat_gprs_false", "GPRS False Activation",  BLUE),
                        ("m2_stat_nms",        "RF  NMS Matched",        GREEN),
                    ]:
                        with dpg.child_window(width=200, height=54, border=True):
                            dpg.add_spacer(height=4)
                            dpg.add_text("—", tag=tag, color=col, indent=10)
                            dpg.add_text(lbl, color=MUTED, indent=10)

                dpg.add_spacer(height=8)

                # ── log window ────────────────────────────────────────────
                with dpg.child_window(height=-1, tag="log_m2_scroll",
                                      border=False):
                    dpg.add_input_text(
                        tag="log_m2_box", multiline=True, readonly=True,
                        width=-1, height=-1,
                        default_value=(
                            "Ready.\n\n"
                            "  HOW TO USE\n"
                            "  ──────────────────────────────────────\n"
                            "  1.  Browse Module 1 output xlsx file  (RF + GPRS sheets)\n"
                            "  2.  Browse Non-Com-Ever file          (HES)\n"
                            "  3.  Browse Meter(in) / Nodes file     (NMS)\n"
                            "  4.  Click  ▶  Run Analysis\n"
                            "  5.  Click  ⬇  Download Report  to save Excel\n\n"
                            "  LOGIC\n"
                            "  ──────────────────────────────────────\n"
                            "  RF  FLOW (with NMS)\n"
                            "  • VLOOKUP 1 : Non-Com Meter ID  vs  RF sheet Meter IDs\n"
                            "               → keep only matched rows\n"
                            "  • FILTER    : Activation Status == False\n"
                            "  • VLOOKUP 2 : Filtered Meter ID  vs  NMS Device Id\n"
                            "               → append NMS columns  (In NMS = Yes/No)\n\n"
                            "  GPRS FLOW (no NMS)\n"
                            "  • VLOOKUP   : Non-Com Meter ID  vs  GPRS sheet Meter IDs\n"
                            "               → keep only matched rows\n"
                            "  • FILTER    : Activation Status == False\n\n"
                            "  OUTPUT WORKBOOK SHEETS\n"
                            "  ──────────────────────────────────────\n"
                            "  • RF               — all Non-Com matched RF meters (all activation statuses)\n"
                            "  • GPRS             — all Non-Com matched GPRS meters (all activation statuses)\n"
                            "  • Summary          — counts & breakdown (module-wise)\n"
                        ),
                    )


            # =============================================================
            #  TAB — Module 3
            # =============================================================
            with dpg.tab(label="  Module 3  —  Smart NIC  "):
                dpg.add_spacer(height=8)

                with dpg.child_window(height=34, border=False):
                    with dpg.group(horizontal=True):
                        dpg.add_text("│", color=AMBER)
                        dpg.add_spacer(width=5)
                        dpg.add_text(
                            "Module 2 RF+GPRS  ▸  VLOOKUP Meter ID vs Smart NIC Activity  "
                            "▸  Add Smart NIC column  ▸  Excel report",
                            color=LABEL,
                        )

                dpg.add_spacer(height=8)

                def m3_card(lbl_tag, head, sub, slot, btn):
                    with dpg.child_window(height=95, border=True):
                        dpg.add_spacer(height=5)
                        dpg.add_text(head, color=AMBER, indent=8)
                        dpg.add_text(sub,  color=MUTED,  indent=8)
                        dpg.add_text("No file selected", tag=lbl_tag,
                                     color=MUTED, indent=8)
                        dpg.add_spacer(height=4)
                        dpg.add_button(
                            label=f"  Browse {btn}",
                            width=-8, height=26, indent=6,
                            callback=_make_browse_cb(slot, btn),
                        )
                        dpg.bind_item_theme(dpg.last_item(), th_browse)

                with dpg.table(header_row=False, borders_innerV=True,
                               policy=dpg.mvTable_SizingStretchSame):
                    dpg.add_table_column()
                    dpg.add_table_column()
                    dpg.add_table_column()
                    with dpg.table_row():
                        with dpg.table_cell():
                            m3_card("lbl_m3_m2",
                                    "Module 2 Output  —  RF + GPRS sheets",
                                    "xlsx  ·  RF sheet + GPRS sheet from Module 2 report",
                                    "m3_m2", "Module 2 Output File")
                        with dpg.table_cell():
                            m3_card("lbl_m3_nic",
                                    "Smart NIC Activity",
                                    "CSV / Excel  ·  New Meter Serial No  column",
                                    "m3_nic", "Smart NIC File")
                        with dpg.table_cell():
                            m3_card("lbl_m3_onm",
                                    "O&M Activity",
                                    "CSV / Excel  ·  Existing Meter No  +  Type of Issues  +  O&M Date",
                                    "m3_onm", "O&M Activity File")

                dpg.add_spacer(height=10)

                with dpg.group(horizontal=True):
                    dpg.add_button(tag="btn_m3_run",
                                   label="  ▶  Run Analysis",
                                   width=230, height=38,
                                   callback=run_m3_analysis)
                    dpg.bind_item_theme("btn_m3_run", th_amber)
                    dpg.add_spacer(width=12)
                    dpg.add_button(tag="btn_m3_dl",
                                   label="  ⬇  Download Report",
                                   width=230, height=38,
                                   enabled=False,
                                   callback=_make_thread_cb(download_m3_report))
                    dpg.bind_item_theme("btn_m3_dl", th_green)

                dpg.add_spacer(height=6)

                dpg.add_progress_bar(tag="prog_m3_bar", default_value=0.0,
                                     width=-1, height=16, overlay="")
                dpg.bind_item_theme("prog_m3_bar", th_prog)
                dpg.add_text("  Idle — browse files then click  ▶  Run Analysis",
                             tag="prog_m3_lbl", color=MUTED)

                dpg.add_spacer(height=8)

                with dpg.group(horizontal=True):
                    for tag, lbl, col in [
                        ("m3_stat_rf",   "RF Meters",         AMBER),
                        ("m3_stat_gprs", "GPRS Meters",       BLUE),
                        ("m3_stat_nic",  "Smart NIC Matched", GREEN),
                    ]:
                        with dpg.child_window(width=200, height=54, border=True):
                            dpg.add_spacer(height=4)
                            dpg.add_text("—", tag=tag, color=col, indent=10)
                            dpg.add_text(lbl, color=MUTED, indent=10)

                dpg.add_spacer(height=8)

                with dpg.child_window(height=-1, tag="log_m3_scroll", border=False):
                    dpg.add_input_text(
                        tag="log_m3_box", multiline=True, readonly=True,
                        width=-1, height=-1,
                        default_value=(
                            "Ready.\n\n"
                            "  HOW TO USE\n"
                            "  ──────────────────────────────────────\n"
                            "  1.  Browse Module 2 output xlsx file  (RF + GPRS sheets)\n"
                            "  2.  Browse Smart NIC Activity file\n"
                            "  3.  Browse O&M Activity file\n"
                            "  4.  Click  ▶  Run Analysis\n"
                            "  5.  Click  ⬇  Download Report  to save Excel\n\n"
                            "  LOGIC\n"
                            "  ──────────────────────────────────────\n"
                            "  Smart NIC column\n"
                            "  • VLOOKUP : Meter ID  vs  New Meter Serial No  (Smart NIC file)\n"
                            "  • Match   → Smart NIC = Yes\n"
                            "  • No match → blank  (#N/A suppressed)\n\n"
                            "  O&M column\n"
                            "  • VLOOKUP : Meter ID  vs  Existing Meter No  (O&M file)\n"
                            "  • Multiple rows per meter → keep most recent O&M Date\n"
                            "  • Value   → Type of Issues from that most recent row\n"
                            "  • No match → blank\n\n"
                            "  Module 2  Activation Status\n"
                            "  • TRUE values are shown as blank (not activated = no value)\n\n"
                            "  P1 / P2 / Govt\n"
                            "  • Added as static rows at the bottom of the RF sheet\n"
                            "  • Not sourced from any module — purple highlight\n\n"
                            "  OUTPUT WORKBOOK SHEETS\n"
                            "  ──────────────────────────────────────\n"
                            "  • RF      — all RF meters + Smart NIC + O&M columns\n"
                            "             + P1 / P2 / Govt rows at bottom\n"
                            "  • GPRS    — all GPRS meters + Smart NIC + O&M columns\n"
                            "  • Summary — counts & breakdown\n"
                        ),
                    )

            # =============================================================
            #  TAB — Module 4
            # =============================================================
            with dpg.tab(label="  Module 4  —  NonCom Spatial Buffer  "):
                dpg.add_spacer(height=8)

                with dpg.child_window(height=34, border=False):
                    with dpg.group(horizontal=True):
                        dpg.add_text("│", color=AMBER)
                        dpg.add_spacer(width=5)
                        dpg.add_text(
                            "NonCom SmartNIC Report  +  WC Smart NIC Planning (GPS)  "
                            "▸  200 m KD-Tree buffer  ▸  Fill Smart NIC serial  +  P1/P2  ▸  NonCom Excel report",
                            color=LABEL,
                        )

                dpg.add_spacer(height=8)

                def m4_card(lbl_tag, head, sub, slot, btn):
                    with dpg.child_window(height=95, border=True):
                        dpg.add_spacer(height=5)
                        dpg.add_text(head, color=AMBER, indent=8)
                        dpg.add_text(sub,  color=MUTED,  indent=8)
                        dpg.add_text("No file selected", tag=lbl_tag,
                                     color=MUTED, indent=8)
                        dpg.add_spacer(height=4)
                        dpg.add_button(
                            label=f"  Browse {btn}",
                            width=-8, height=26, indent=6,
                            callback=_make_browse_cb(slot, btn),
                        )
                        dpg.bind_item_theme(dpg.last_item(), th_browse)

                with dpg.table(header_row=False, borders_innerV=True,
                               policy=dpg.mvTable_SizingStretchSame):
                    dpg.add_table_column()
                    dpg.add_table_column()
                    dpg.add_table_column()
                    with dpg.table_row():
                        with dpg.table_cell():
                            m4_card("lbl_m4_noncom",
                                    "NonCom SmartNIC Report  (existing report)",
                                    "CSV / Excel  ·  Meter ID  +  Latitude / Longitude columns",
                                    "m4_noncom", "NonCom File")
                        with dpg.table_cell():
                            m4_card("lbl_m4_plan",
                                    "WC Smart NIC Planning  (MEG / GPS source)",
                                    "CSV / Excel  ·  New Meter Serial No  +  Geo Location column",
                                    "m4_plan", "Planning File")
                        with dpg.table_cell():
                            m4_card("lbl_m4_act",
                                    "WC Smart NIC Activity  (installed meters)",
                                    "CSV / Excel  ·  New Meter Serial No  (VLOOKUP for Smart NIC Status)",
                                    "m4_act", "Activity File")

                dpg.add_spacer(height=10)

                with dpg.group(horizontal=True):
                    dpg.add_button(tag="btn_m4_run",
                                   label="  ▶  Run Analysis",
                                   width=230, height=38,
                                   callback=run_m4_analysis)
                    dpg.bind_item_theme("btn_m4_run", th_amber)
                    dpg.add_spacer(width=12)
                    dpg.add_button(tag="btn_m4_dl",
                                   label="  ⬇  Download Report",
                                   width=230, height=38,
                                   enabled=False,
                                   callback=_make_thread_cb(download_m4_report))
                    dpg.bind_item_theme("btn_m4_dl", th_green)

                dpg.add_spacer(height=6)

                dpg.add_progress_bar(tag="prog_m4_bar", default_value=0.0,
                                     width=-1, height=16, overlay="")
                dpg.bind_item_theme(dpg.last_item(), th_prog)
                dpg.add_text("  Idle — browse files then click  ▶  Run Analysis",
                             tag="prog_m4_lbl", color=MUTED)

                dpg.add_spacer(height=8)

                with dpg.group(horizontal=True):
                    for tag, lbl, col in [
                        ("m4_stat_matched", "Smart NIC filled",  AMBER),
                        ("m4_stat_p1",      "P1 meters",         GREEN),
                        ("m4_stat_p2",      "P2 meters",         BLUE),
                    ]:
                        with dpg.child_window(width=210, height=54, border=True):
                            dpg.add_spacer(height=4)
                            dpg.add_text("—", tag=tag, color=col, indent=10)
                            dpg.add_text(lbl, color=MUTED, indent=10)

                dpg.add_spacer(height=8)

                with dpg.child_window(height=-1, tag="log_m4_scroll", border=False):
                    dpg.add_input_text(
                        tag="log_m4_box", multiline=True, readonly=True,
                        width=-1, height=-1,
                        default_value=(
                            "Ready.\n\n"
                            "  HOW TO USE\n"
                            "  ──────────────────────────────────────\n"
                            "  1.  Browse NonCom SmartNIC Report  (any existing report CSV/xlsx)\n"
                            "      Required columns: Meter ID, Communication Type,\n"
                            "                        Latitude, Longitude\n"
                            "  2.  Browse WC Smart NIC Planning file  (MEG / GPS source)\n"
                            "      Required columns: New Meter Serial No, Geo Location\n"
                            "  3.  Browse WC Smart NIC Activity file  (installed meters)\n"
                            "      Required columns: New Meter Serial No\n"
                            "      Used for: Smart NIC Status VLOOKUP\n"
                            "  4.  Click  ▶  Run Analysis\n"
                            "  5.  Click  ⬇  Download Report  to save NonCom Excel\n\n"
                            "  LOGIC\n"
                            "  ──────────────────────────────────────\n"
                            "  • Runs 200 m KD-Tree spatial buffer between\n"
                            "    Planning MEG meters (GPS from Geo Location col)\n"
                            "    and NonCom meters (Latitude / Longitude cols)\n\n"
                            "  • MEG priority by noncom count in buffer:\n"
                            "      P1  →  >5 noncom meters within 200 m\n"
                            "      P2  →  1–5 noncom meters within 200 m\n\n"
                            "  • Each noncom meter:\n"
                            "      Smart NIC  ←  MEG serial number(s) within 200 m\n"
                            "      P1 / P2    ←  inherits highest priority of enclosing MEG\n\n"
                            "  OUTPUT WORKBOOK SHEETS\n"
                            "  ──────────────────────────────────────\n"
                            "  • Never Communicated  — all rows  (Smart NIC + P1/P2 added)\n"
                            "  • GPRS                — GPRS subset\n"
                            "  • RF                  — RF subset\n"
                            "  • Smart NIC Pending   — rows where Smart NIC was filled\n"
                            "  • Summary             — counts & colour legend\n"
                        ),
                    )

            # =============================================================
            #  TAB — Module 4.5
            # =============================================================
            with dpg.tab(label="  Module 4.5  —  Govt GPRS Convert  "):
                dpg.add_spacer(height=8)

                with dpg.child_window(height=34, border=False):
                    with dpg.group(horizontal=True):
                        dpg.add_text("│", color=AMBER)
                        dpg.add_spacer(width=5)
                        dpg.add_text(
                            "Module 4 Report  +  Govt Meter List  "
                            "▸  VLOOKUP  Meter ID  vs  meter number  "
                            "▸  adds  'Need To Convert GPRS (Govt)'  +  'Remark'  columns",
                            color=LABEL,
                        )

                dpg.add_spacer(height=8)

                with dpg.table(header_row=False, borders_innerV=True,
                               policy=dpg.mvTable_SizingStretchSame):
                    dpg.add_table_column()
                    dpg.add_table_column()
                    with dpg.table_row():
                        with dpg.table_cell():
                            with dpg.child_window(height=95, border=True):
                                dpg.add_spacer(height=5)
                                dpg.add_text("Module 4 Output Report",
                                             color=AMBER, indent=8)
                                dpg.add_text(
                                    "Excel  ·  NonCom_SmartNIC_P1P2_Report_*.xlsx",
                                    color=MUTED, indent=8)
                                dpg.add_text("No file selected", tag="lbl_m45_report",
                                             color=MUTED, indent=8)
                                dpg.add_spacer(height=4)
                                dpg.add_button(
                                    label="  Browse Report File",
                                    width=-8, height=26, indent=6,
                                    callback=_make_browse_cb("m45_report", "Module 4 Report"),
                                )
                                dpg.bind_item_theme(dpg.last_item(), th_browse)
                        with dpg.table_cell():
                            with dpg.child_window(height=95, border=True):
                                dpg.add_spacer(height=5)
                                dpg.add_text("Govt Meter List  (optional file)",
                                             color=AMBER, indent=8)
                                dpg.add_text(
                                    "CSV / Excel  ·  column: 'meter number'  —  "
                                    "or paste meters below instead",
                                    color=MUTED, indent=8)
                                dpg.add_text("No file selected", tag="lbl_m45_govt",
                                             color=MUTED, indent=8)
                                dpg.add_spacer(height=4)
                                dpg.add_button(
                                    label="  Browse Govt List File",
                                    width=-8, height=26, indent=6,
                                    callback=_make_browse_cb("m45_govt", "Govt Meter List"),
                                )
                                dpg.bind_item_theme(dpg.last_item(), th_browse)

                dpg.add_spacer(height=10)

                dpg.add_text("  ...or paste Govt meter numbers here  "
                             "(one per line, or comma/space separated):",
                             color=LABEL)
                dpg.add_input_text(tag="txt_m45_paste", multiline=True,
                                    width=-1, height=90,
                                    hint="22262118\n22259448\n22262324\n...")

                dpg.add_spacer(height=10)

                with dpg.group(horizontal=True):
                    dpg.add_button(
                        tag="btn_m45_run",
                        label="  ▶  Run Analysis",
                        width=230, height=38,
                        callback=lambda: run_m45_analysis(dpg.get_value("txt_m45_paste")),
                    )
                    dpg.bind_item_theme("btn_m45_run", th_amber)
                    dpg.add_spacer(width=12)
                    dpg.add_button(tag="btn_m45_dl",
                                   label="  ⬇  Download Report",
                                   width=230, height=38,
                                   enabled=False,
                                   callback=_make_thread_cb(download_m45_report))
                    dpg.bind_item_theme("btn_m45_dl", th_green)

                dpg.add_spacer(height=6)

                dpg.add_progress_bar(tag="prog_m45_bar", default_value=0.0,
                                     width=-1, height=16, overlay="")
                dpg.bind_item_theme(dpg.last_item(), th_prog)
                dpg.add_text("  Idle — browse the report, supply a Govt list, then  ▶  Run Analysis",
                             tag="prog_m45_lbl", color=MUTED)

                dpg.add_spacer(height=8)

                with dpg.group(horizontal=True):
                    for tag, lbl, col in [
                        ("m45_stat_govt",    "Govt meters supplied", AMBER),
                        ("m45_stat_matched", "Rows flagged",          GREEN),
                    ]:
                        with dpg.child_window(width=210, height=54, border=True):
                            dpg.add_spacer(height=4)
                            dpg.add_text("—", tag=tag, color=col, indent=10)
                            dpg.add_text(lbl, color=MUTED, indent=10)

                dpg.add_spacer(height=8)

                with dpg.child_window(height=-1, tag="log_m45_scroll", border=False):
                    dpg.add_input_text(
                        tag="log_m45_box", multiline=True, readonly=True,
                        width=-1, height=-1,
                        default_value=(
                            "Ready.\n\n"
                            "  HOW TO USE\n"
                            "  ──────────────────────────────────────\n"
                            "  1.  Browse the Module 4 output report\n"
                            "      (NonCom_SmartNIC_P1P2_Report_*.xlsx)\n"
                            "  2.  Supply the Govt meter list — EITHER:\n"
                            "        • Browse a file with a 'meter number' column, OR\n"
                            "        • Paste meter numbers into the box above\n"
                            "      (you can use both at once — they get combined)\n"
                            "  3.  Click  ▶  Run Analysis\n"
                            "  4.  Click  ⬇  Download Report\n\n"
                            "  LOGIC  —  'Need To Convert GPRS (Govt)'\n"
                            "  ──────────────────────────────────────\n"
                            "  • VLOOKUP:  Meter ID  (report)  vs  meter number  (govt)\n"
                            "  • Found     →  'Need To Convert GPRS (Govt)' =\n"
                            "                  the matching meter number from the govt file\n"
                            "  • Not found →  left blank\n"
                            "  • Applied to every per-meter sheet:\n"
                            "      Never Communicated, GPRS, RF, Smart NIC Pending\n"
                            "  • 'Smart NIC To Be Installed' and 'Summary' are\n"
                            "    copied through unchanged (they're per-gateway,\n"
                            "    not per-meter, so the flag doesn't apply there)\n\n"
                            "  LOGIC  —  'Remark'  (first matching rule wins)\n"
                            "  ──────────────────────────────────────\n"
                            "  1. Need To Convert GPRS (Govt) not blank\n"
                            "       →  Plan to convert RF to GPRS\n"
                            "  2. O&M says exactly 'NIC Card Replace' (any case)\n"
                            "       →  NIC Card Replace\n"
                            "       (does NOT match 'NIC Card Faulty' or\n"
                            "        'NIC Card Re-Inserted' — those are different)\n"
                            "  3. Smart NIC Status = Installed\n"
                            "       →  Gateway in range/No communication\n"
                            "  4. P1 column has a value   →  P1\n"
                            "     P2 column has a value   →  P2\n"
                            "     (these never both occur on the same row)\n"
                            "  5. Activation Status = False  AND  In NMS = Yes\n"
                            "       →  False/in NMS\n"
                            "  6. Activation Status = False  (alone)\n"
                            "       →  False\n"
                            "  7. In NMS = Yes\n"
                            "       →  In NMS\n"
                            "  8. None of the above\n"
                            "       →  Scatterd /Need Planning\n"
                        ),
                    )

            # =============================================================
            #  TAB — Module 5
            # =============================================================
            with dpg.tab(label="  Module 5  —  Non Com DT Meters  "):
                dpg.add_spacer(height=8)

                with dpg.child_window(height=34, border=False):
                    with dpg.group(horizontal=True):
                        dpg.add_text("│", color=AMBER)
                        dpg.add_spacer(width=5)
                        dpg.add_text(
                            "DT Meter Installation  ▸  VLOOKUP Scan New Meter Serial No "
                            "vs Meter Number (Comm Ever)  ▸  keep #N/A  ▸  Non Com aging report",
                            color=LABEL,
                        )

                dpg.add_spacer(height=8)

                def m5_card(lbl_tag, head, sub, slot, btn):
                    with dpg.child_window(height=95, border=True):
                        dpg.add_spacer(height=5)
                        dpg.add_text(head, color=AMBER, indent=8)
                        dpg.add_text(sub,  color=MUTED,  indent=8)
                        dpg.add_text("No file selected", tag=lbl_tag,
                                     color=MUTED, indent=8)
                        dpg.add_spacer(height=4)
                        dpg.add_button(
                            label=f"  Browse {btn}",
                            width=-8, height=26, indent=6,
                            callback=_make_browse_cb(slot, btn),
                        )
                        dpg.bind_item_theme(dpg.last_item(), th_browse)

                with dpg.table(header_row=False, borders_innerV=True,
                               policy=dpg.mvTable_SizingStretchSame):
                    dpg.add_table_column()
                    dpg.add_table_column()
                    with dpg.table_row():
                        with dpg.table_cell():
                            m5_card("lbl_m5_dt",
                                    "WFM  —  DT Meter Installation",
                                    "CSV / Excel   ·   Scan New Meter Serial No  +  Geo Location  +  Circle / Division / Sub-Division",
                                    "m5_dt", "DT Meter File")
                        with dpg.table_cell():
                            m5_card("lbl_m5_ce",
                                    "HES  —  Communication Ever",
                                    "CSV / Excel   ·   Meter Number column",
                                    "m5_ce", "Comm Ever File")

                dpg.add_spacer(height=10)

                with dpg.group(horizontal=True):
                    dpg.add_button(tag="btn_m5_run",
                                   label="  ▶  Run Analysis",
                                   width=230, height=38,
                                   callback=run_m5_analysis)
                    dpg.bind_item_theme("btn_m5_run", th_amber)
                    dpg.add_spacer(width=12)
                    dpg.add_button(tag="btn_m5_dl",
                                   label="  ⬇  Download Report",
                                   width=230, height=38,
                                   enabled=False,
                                   callback=download_m5_report)
                    dpg.bind_item_theme("btn_m5_dl", th_green)

                dpg.add_spacer(height=6)

                dpg.add_progress_bar(tag="prog_m5_bar", default_value=0.0,
                                     width=-1, height=16, overlay="")
                dpg.bind_item_theme("prog_m5_bar", th_prog)
                dpg.add_text("  Idle — browse files then click  ▶  Run Analysis",
                             tag="prog_m5_lbl", color=MUTED)

                dpg.add_spacer(height=8)

                with dpg.group(horizontal=True):
                    for tag, lbl, col in [
                        ("m5_stat_never", "Never Communicated", AMBER),
                        ("m5_stat_gprs",  "GPRS",              BLUE),
                        ("m5_stat_rf",    "RF",                GREEN),
                    ]:
                        with dpg.child_window(width=210, height=54, border=True):
                            dpg.add_spacer(height=4)
                            dpg.add_text("—", tag=tag, color=col, indent=10)
                            dpg.add_text(lbl, color=MUTED, indent=10)

                dpg.add_spacer(height=8)

                with dpg.child_window(height=-1, tag="log_m5_scroll", border=False):
                    dpg.add_input_text(
                        tag="log_m5_box", multiline=True, readonly=True,
                        width=-1, height=-1,
                        default_value=(
                            "Ready.\n\n"
                            "  HOW TO USE\n"
                            "  ──────────────────────────────────────\n"
                            "  1.  Browse DT Meter Installation file  (WFM)\n"
                            "      Required columns: Scan New Meter Serial No,\n"
                            "                        Communication Type,\n"
                            "                        Installation Date & Time,\n"
                            "                        Geo Location,\n"
                            "                        Circle Name, Division Name, Sub-Division Name\n"
                            "  2.  Browse Communication Ever file  (HES)\n"
                            "      Required columns: Meter Number\n"
                            "  3.  Click  ▶  Run Analysis\n"
                            "  4.  Click  ⬇  Download Report  to save Excel\n\n"
                            "  LOGIC\n"
                            "  ──────────────────────────────────────\n"
                            "  VLOOKUP : Scan New Meter Serial No  (DT file)\n"
                            "         vs Meter Number              (Comm Ever file)\n"
                            "  • Found   → communicated meter  (excluded)\n"
                            "  • #N/A    → Never Communicated meter  (kept in report)\n\n"
                            "  AGING is computed from Installation Date to TODAY:\n"
                            "    Gap  = number of days since installation\n"
                            "    Days = band  (0-5 / 6-30 / 31-60 / 61-90 / 90+)\n\n"
                            "  OUTPUT WORKBOOK SHEETS\n"
                            "  ──────────────────────────────────────\n"
                            "  • Non Com DT  — all never com meters\n"
                            "                    columns: Meter ID | Communication Type |\n"
                            "                             Installation Date | Gap | Days |\n"
                            "                             Latitude | Longitude |\n"
                            "                             Circle | Division | Sub-Division\n"
                            "  • GPRS          — GPRS-only subset\n"
                            "  • RF            — RF-only subset\n"
                            "  • Summary       — counts + aging breakdown + colour legend\n\n"
                            "  ROW COLOUR  =  Aging band\n"
                            "    Green   0–5 days     Yellow  6–30 days\n"
                            "    Orange  31–60 days   Pink    61–90 days\n"
                            "    Red     90+ days\n"
                        ),
                    )

            # =============================================================
            #  TAB — Module 6
            # =============================================================
            with dpg.tab(label="  Module 6  —  Non Com Gateways  "):
                dpg.add_spacer(height=8)

                with dpg.child_window(height=34, border=False):
                    with dpg.group(horizontal=True):
                        dpg.add_text("│", color=AMBER)
                        dpg.add_spacer(width=5)
                        dpg.add_text(
                            "Gateway Installation  ▸  VLOOKUP Gateway Serial Number "
                            "vs node_id (NMS)  ▸  keep #N/A  ▸  Non Com aging report",
                            color=LABEL,
                        )

                dpg.add_spacer(height=8)

                def m6_card(lbl_tag, head, sub, slot, btn):
                    with dpg.child_window(height=95, border=True):
                        dpg.add_spacer(height=5)
                        dpg.add_text(head, color=AMBER, indent=8)
                        dpg.add_text(sub,  color=MUTED,  indent=8)
                        dpg.add_text("No file selected", tag=lbl_tag,
                                     color=MUTED, indent=8)
                        dpg.add_spacer(height=4)
                        dpg.add_button(
                            label=f"  Browse {btn}",
                            width=-8, height=26, indent=6,
                            callback=_make_browse_cb(slot, btn),
                        )
                        dpg.bind_item_theme(dpg.last_item(), th_browse)

                with dpg.table(header_row=False, borders_innerV=True,
                               policy=dpg.mvTable_SizingStretchSame):
                    dpg.add_table_column()
                    dpg.add_table_column()
                    with dpg.table_row():
                        with dpg.table_cell():
                            m6_card("lbl_m6_gw",
                                    "WFM  —  Gateway Installation",
                                    "CSV / Excel   ·   Gateway Serial Number  +  Geo Location  +  Circle / Division / Sub-Division",
                                    "m6_gw", "Gateway Installation File")
                        with dpg.table_cell():
                            m6_card("lbl_m6_nms",
                                    "NMS  —  Gateway",
                                    "CSV / Excel   ·   node_id column",
                                    "m6_nms", "NMS Gateway File")

                dpg.add_spacer(height=10)

                with dpg.group(horizontal=True):
                    dpg.add_button(tag="btn_m6_run",
                                   label="  ▶  Run Analysis",
                                   width=230, height=38,
                                   callback=run_m6_analysis)
                    dpg.bind_item_theme("btn_m6_run", th_amber)
                    dpg.add_spacer(width=12)
                    dpg.add_button(tag="btn_m6_dl",
                                   label="  ⬇  Download Report",
                                   width=230, height=38,
                                   enabled=False,
                                   callback=download_m6_report)
                    dpg.bind_item_theme("btn_m6_dl", th_green)

                dpg.add_spacer(height=6)

                dpg.add_progress_bar(tag="prog_m6_bar", default_value=0.0,
                                     width=-1, height=16, overlay="")
                dpg.bind_item_theme("prog_m6_bar", th_prog)
                dpg.add_text("  Idle — browse files then click  ▶  Run Analysis",
                             tag="prog_m6_lbl", color=MUTED)

                dpg.add_spacer(height=8)

                with dpg.group(horizontal=True):
                    for tag, lbl, col in [
                        ("m6_stat_never", "Never Communicated", AMBER),
                    ]:
                        with dpg.child_window(width=210, height=54, border=True):
                            dpg.add_spacer(height=4)
                            dpg.add_text("—", tag=tag, color=col, indent=10)
                            dpg.add_text(lbl, color=MUTED, indent=10)

                dpg.add_spacer(height=8)

                with dpg.child_window(height=-1, tag="log_m6_scroll", border=False):
                    dpg.add_input_text(
                        tag="log_m6_box", multiline=True, readonly=True,
                        width=-1, height=-1,
                        default_value=(
                            "Ready.\n\n"
                            "  HOW TO USE\n"
                            "  ──────────────────────────────────────\n"
                            "  1.  Browse Gateway Installation file  (WFM)\n"
                            "      Required columns: Gateway Serial Number,\n"
                            "                        Installation Date,\n"
                            "                        Geo Location for Installation,\n"
                            "                        Circle Name, Division Name, Sub-Division Name\n"
                            "  2.  Browse Gateway file  (NMS)\n"
                            "      Required columns: node_id\n"
                            "  3.  Click  ▶  Run Analysis\n"
                            "  4.  Click  ⬇  Download Report  to save Excel\n\n"
                            "  LOGIC\n"
                            "  ──────────────────────────────────────\n"
                            "  VLOOKUP : Gateway Serial Number  (WFM file)\n"
                            "         vs node_id                (NMS file)\n"
                            "  • Found   → communicated gateway  (excluded)\n"
                            "  • #N/A    → Never Communicated gateway  (kept in report)\n\n"
                            "  AGING is computed from Installation Date to TODAY:\n"
                            "    Gap  = number of days since installation\n"
                            "    Days = band  (0-5 / 6-30 / 31-60 / 61-90 / 90+)\n\n"
                            "  OUTPUT WORKBOOK SHEETS\n"
                            "  ──────────────────────────────────────\n"
                            "  • Non Com Gateway  — all never com gateways\n"
                            "                    columns: Gateway Serial Number |\n"
                            "                             Installation Date | Gap | Days |\n"
                            "                             Latitude | Longitude |\n"
                            "                             Circle | Division | Sub-Division\n"
                            "  • Summary            — counts + aging breakdown + colour legend\n\n"
                            "  ROW COLOUR  =  Aging band\n"
                            "    Green   0–5 days     Yellow  6–30 days\n"
                            "    Orange  31–60 days   Pink    61–90 days\n"
                            "    Red     90+ days\n"
                        ),
                    )

            # =============================================================
            #  TAB — Module 7
            # =============================================================
            with dpg.tab(label="  Module 7  —  Smart NIC Non Com  "):
                dpg.add_spacer(height=8)

                with dpg.child_window(height=34, border=False):
                    with dpg.group(horizontal=True):
                        dpg.add_text("│", color=AMBER)
                        dpg.add_spacer(width=5)
                        dpg.add_text(
                            "Smart NIC Activity  ▸  VLOOKUP New Meter Serial No "
                            "vs Gateway sub_id  ▸  keep #N/A  ▸  Non Com aging report",
                            color=LABEL,
                        )

                dpg.add_spacer(height=8)

                def m7_card(lbl_tag, head, sub, slot, btn):
                    with dpg.child_window(height=95, border=True):
                        dpg.add_spacer(height=5)
                        dpg.add_text(head, color=AMBER, indent=8)
                        dpg.add_text(sub,  color=MUTED,  indent=8)
                        dpg.add_text("No file selected", tag=lbl_tag,
                                     color=MUTED, indent=8)
                        dpg.add_spacer(height=4)
                        dpg.add_button(
                            label=f"  Browse {btn}",
                            width=-8, height=26, indent=6,
                            callback=_make_browse_cb(slot, btn),
                        )
                        dpg.bind_item_theme(dpg.last_item(), th_browse)

                with dpg.table(header_row=False, borders_innerV=True,
                               policy=dpg.mvTable_SizingStretchSame):
                    dpg.add_table_column()
                    dpg.add_table_column()
                    with dpg.table_row():
                        with dpg.table_cell():
                            m7_card("lbl_m7_nic",
                                    "WFM  —  Smart NIC Activity",
                                    "CSV / Excel   ·   New Meter Serial No  +  Installation Date & Time  +  Geo Location  +  Circle / Division / Sub-Division",
                                    "m7_nic", "Smart NIC Activity File")
                        with dpg.table_cell():
                            m7_card("lbl_m7_gw",
                                    "NMS  —  Gateway",
                                    "CSV / Excel   ·   sub_id column",
                                    "m7_gw", "NMS Gateway File")

                dpg.add_spacer(height=10)

                with dpg.group(horizontal=True):
                    dpg.add_button(tag="btn_m7_run",
                                   label="  ▶  Run Analysis",
                                   width=230, height=38,
                                   callback=run_m7_analysis)
                    dpg.bind_item_theme("btn_m7_run", th_amber)
                    dpg.add_spacer(width=12)
                    dpg.add_button(tag="btn_m7_dl",
                                   label="  ⬇  Download Report",
                                   width=230, height=38,
                                   enabled=False,
                                   callback=_make_thread_cb(download_m7_report))
                    dpg.bind_item_theme("btn_m7_dl", th_green)

                dpg.add_spacer(height=6)

                dpg.add_progress_bar(tag="prog_m7_bar", default_value=0.0,
                                     width=-1, height=16, overlay="")
                dpg.bind_item_theme("prog_m7_bar", th_prog)
                dpg.add_text("  Idle — browse files then click  ▶  Run Analysis",
                             tag="prog_m7_lbl", color=MUTED)

                dpg.add_spacer(height=8)

                with dpg.group(horizontal=True):
                    for tag, lbl, col in [
                        ("m7_stat_total", "Total Smart NIC Activity", AMBER),
                        ("m7_stat_found", "Communicated",             GREEN),
                        ("m7_stat_never", "Never Communicated",       RED),
                    ]:
                        with dpg.child_window(width=210, height=54, border=True):
                            dpg.add_spacer(height=4)
                            dpg.add_text("—", tag=tag, color=col, indent=10)
                            dpg.add_text(lbl, color=MUTED, indent=10)

                dpg.add_spacer(height=8)

                with dpg.child_window(height=-1, tag="log_m7_scroll", border=False):
                    dpg.add_input_text(
                        tag="log_m7_box", multiline=True, readonly=True,
                        width=-1, height=-1,
                        default_value=(
                            "Ready.\n\n"
                            "  HOW TO USE\n"
                            "  ──────────────────────────────────────\n"
                            "  1.  Browse Smart NIC Activity file  (WFM)\n"
                            "      Required columns: New Meter Serial No,\n"
                            "                        Installation Date & Time,\n"
                            "                        Geo Location,\n"
                            "                        Circle Name, Division Name, Sub-Division Name\n"
                            "  2.  Browse Gateway file  (NMS)\n"
                            "      Required columns: sub_id\n"
                            "  3.  Click  ▶  Run Analysis\n"
                            "  4.  Click  ⬇  Download Report  to save Excel\n\n"
                            "  LOGIC\n"
                            "  ──────────────────────────────────────\n"
                            "  VLOOKUP : New Meter Serial No  (Smart NIC Activity)\n"
                            "         vs sub_id               (NMS Gateway file)\n"
                            "  • Found   → Communicated meter  (excluded)\n"
                            "  • #N/A    → Smart NIC Never Communicated  (kept in report)\n\n"
                            "  AGING is computed from Installation Date to TODAY:\n"
                            "    Gap  = number of days since installation\n"
                            "    Days = band  (0-5 / 6-30 / 31-60 / 61-90 / 90+)\n"
                            "    Aging = Fresh / Recent / Moderate / Old / Critical\n\n"
                            "  OUTPUT WORKBOOK SHEETS\n"
                            "  ──────────────────────────────────────\n"
                            "  • Non Com SmartNIC  — all never com meters\n"
                            "                    columns: New Meter Serial No |\n"
                            "                             Installation Date | Gap | Days | Aging |\n"
                            "                             Latitude | Longitude |\n"
                            "                             Circle | Division | Sub-Division\n"
                            "  • Summary             — counts + aging breakdown + colour legend\n\n"
                            "  ROW COLOUR  =  Aging band\n"
                            "    Green   0–5 days     Yellow  6–30 days\n"
                            "    Orange  31–60 days   Pink    61–90 days\n"
                            "    Red     90+ days\n"
                        ),
                    )

    dpg.set_primary_window("root", True)


# =============================================================================
#  MAIN
# =============================================================================
def main():
    build()
    dpg.show_viewport()
    try:
        while dpg.is_dearpygui_running():
            w = dpg.get_viewport_client_width()
            h = dpg.get_viewport_client_height()
            dpg.set_item_width("root",  w)
            dpg.set_item_height("root", h)
            dpg.render_dearpygui_frame()
    except KeyboardInterrupt:
        pass
    finally:
        dpg.destroy_context()

if __name__ == "__main__":
    main()