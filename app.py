# ba_rate_pages_app.py  —  streamlit run app.py

import copy
import glob
import hashlib
import io
import json
import os
import re
import shutil
import tempfile
import time
from decimal import Decimal, ROUND_HALF_UP
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

import numpy as np
import openpyxl
import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.hyperlink import Hyperlink

import subprocess, sys

from config.constants import BOP_DETECT_ORDER, CP_SLOTS

st.set_page_config(
    page_title="RatePage Builder · Nationwide",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─── Session state ────────────────────────────────────────────────────────────
REQUIRED = ["NGIC", "MM", "NACO", "NAFF", "NICOF", "HICNJ", "CCMIC", "NWAG"]
OPTIONAL = ["CW"]
ALL_KEYS = REQUIRED + OPTIONAL

for k in ALL_KEYS:
    st.session_state.setdefault(f"file_{k}", None)
st.session_state.setdefault("save_dir",    "")
st.session_state.setdefault("sched_mod",   0)
st.session_state.setdefault("run_status",  "idle")
st.session_state.setdefault("run_msg",     "")
st.session_state.setdefault("xlsx_path",   "")
st.session_state.setdefault("pdf_path",    "")
st.session_state.setdefault("pdf_status",  "idle")
st.session_state.setdefault("lob",          "Business Auto")
st.session_state.setdefault("confirm_step", "idle")
st.session_state.setdefault("upload_reset", 0)
st.session_state.setdefault("mode",          "individual")
st.session_state.setdefault("multi_src_dir", "")
st.session_state.setdefault("multi_save_dir","")
st.session_state.setdefault("multi_gen_pdf", False)
st.session_state.setdefault("multi_step",    "idle")
st.session_state.setdefault("multi_results", [])
st.session_state.setdefault("multi_sched",        0)    # kept for compat
st.session_state.setdefault("multi_sched_map",    {})   # {state_name: int} per-state mods
st.session_state.setdefault("multi_sched_mode",   "upload")  # "upload" | "manual"
st.session_state.setdefault("multi_sched_excel",  {})   # raw parsed excel {state: rating}

# ─── Farm Auto session state (mirrors BA, namespaced with fa_) ───────────────
for k in ALL_KEYS:
    st.session_state.setdefault(f"fa_file_{k}", None)
st.session_state.setdefault("fa_save_dir",    "")
st.session_state.setdefault("fa_sched_mod",   0)
st.session_state.setdefault("fa_run_status",  "idle")
st.session_state.setdefault("fa_run_msg",     "")
st.session_state.setdefault("fa_xlsx_path",   "")
st.session_state.setdefault("fa_pdf_path",    "")
st.session_state.setdefault("fa_pdf_status",  "idle")
st.session_state.setdefault("fa_confirm_step","idle")
st.session_state.setdefault("fa_upload_reset",0)
st.session_state.setdefault("fa_mode",        "individual")
st.session_state.setdefault("fa_multi_src_dir", "")
st.session_state.setdefault("fa_multi_save_dir","")
st.session_state.setdefault("fa_multi_gen_pdf", False)
st.session_state.setdefault("fa_multi_step",    "idle")
st.session_state.setdefault("fa_multi_results", [])
st.session_state.setdefault("fa_multi_sched",      0)
st.session_state.setdefault("fa_multi_sched_map", {})
st.session_state.setdefault("fa_multi_sched_mode", "upload")
st.session_state.setdefault("fa_multi_sched_excel",{})

# ─── BOP (Business Owners Policy — All Programs) session state ──────────────
BOP_REQUIRED = ["NGIC"]
BOP_OPTIONAL = ["CW", "MM", "NACO", "NAFF", "NICOF", "HICNJ"]
BOP_ALL_KEYS = BOP_REQUIRED + BOP_OPTIONAL

for k in BOP_ALL_KEYS:
    st.session_state.setdefault(f"bop_file_{k}", None)
st.session_state.setdefault("bop_mode",         "individual")  # "individual" | "small_market"
st.session_state.setdefault("bop_sm_upload_reset", 0)
for k in ("SM", "ATA", "CW"):
    st.session_state.setdefault(f"bop_sm_file_{k}", None)
st.session_state.setdefault("bop_save_dir",     "")
st.session_state.setdefault("bop_run_status",   "idle")
st.session_state.setdefault("bop_run_msg",      "")
st.session_state.setdefault("bop_xlsx_paths",   [])
st.session_state.setdefault("bop_pdf_paths",    [])
st.session_state.setdefault("bop_pdf_status",   "idle")
st.session_state.setdefault("bop_confirm_step", "idle")
st.session_state.setdefault("bop_upload_reset", 0)
st.session_state.setdefault("bop_version", "Default")
# Appetite is an add-on checkbox, not a version — ignored while bop_version
# is "Default" (that case resolves both version and Appetite per-state from
# the "Version By State" tab).
st.session_state.setdefault("bop_appetite", False)
# Rating Plans' State IRPM Modification Plan table (RPMP) — entered as a
# percentage (0-100) here, converted to a fraction before being passed to
# BOP.BOPRatePages.run()'s irpm_credit/irpm_debit.
st.session_state.setdefault("bop_irpm_credit", 0.0)
st.session_state.setdefault("bop_irpm_debit", 0.0)
# Which programs/version the current bop_xlsx_paths were actually built
# with — captured at build time so the PDF step doesn't depend on the live
# checkboxes, which the user could change while looking at the results.
st.session_state.setdefault("bop_built_programs", [])
st.session_state.setdefault("bop_built_version",  "2.0")
st.session_state.setdefault("bop_built_appetite", False)
# Optional "max PDF size" — when set, a PDF over this many MB is split into
# "_part1"/"_part2"/... files each under the limit (see split_pdf_by_size).
# None (the default, nothing typed) keeps today's single-PDF behavior.
# bop_pdf_max_mb is the key-bound number_input's own value; it's only
# rendered while bop_pdf_status != "success", and — same gotcha as the
# program checkboxes above — Streamlit drops a key-bound widget's
# session_state entry once it goes a run without being rendered. The
# Territory Definitions PDF button is clicked several reruns after that
# widget stops rendering, so reading bop_pdf_max_mb directly at that point
# silently sees None even if the user typed a limit. bop_pdf_max_mb_store
# mirrors it into a plain (non-widget) key right after each render, the
# same pattern already used for bop_programs_store/bop_sel_all_store; every
# downstream PDF-generation call reads the store, never the raw widget key.
st.session_state.setdefault("bop_pdf_max_mb", None)
st.session_state.setdefault("bop_pdf_max_mb_store", None)
# Actual PDF paths produced by the last "Generate PDF Documents" run — may
# hold more entries than bop_xlsx_paths/bop_pdf_paths when a split happened.
st.session_state.setdefault("bop_pdf_final_paths", [])
# Optional standalone Territory Definitions PDF (All Programs, 2.0 only —
# excluded from the main PDF above since its 82k-row sheet dominates export
# time; generated separately only if the user wants it).
st.session_state.setdefault("bop_terr_pdf_status", "idle")
st.session_state.setdefault("bop_terr_pdf_paths",  [])
st.session_state.setdefault("bop_terr_pdf_msg",    "")
# Program selection — nothing pre-checked; the user must explicitly pick at
# least one LOB (see the "Program(s) selected" Readiness row below).
# The *_store keys are plain session values that mirror the checkbox widgets:
# widget state is dropped by Streamlit whenever a rerun happens before the
# checkboxes render (e.g. clicking the Version toggle above them), so the
# checkboxes are re-seeded from these mirrors every run.
BOP_AVAILABLE_PROGRAMS = ["All Programs", "All Peril", "Hab", "Auto Service", "Retail", "Service", "Office", "Wholesale", "Food Service", "Optional Coverages", "Rating Plans", "Class Modifier", "Common Rules", "Additional Rules"]
st.session_state.setdefault("bop_sel_all_store",   False)
st.session_state.setdefault("bop_programs_store",  [])
st.session_state.setdefault("bop_programs",        [])

# All Programs consistency-check (audit_all_programs_split.py) — uses the
# same uploaded ratebooks as rate-page generation above.
st.session_state.setdefault("bop_audit_status",       "idle")   # idle | processing | success | error
st.session_state.setdefault("bop_audit_msg",           "")
st.session_state.setdefault("bop_audit_summary",       None)    # pd.DataFrame
st.session_state.setdefault("bop_audit_detail",        None)    # pd.DataFrame
st.session_state.setdefault("bop_audit_completeness",  None)    # pd.DataFrame
st.session_state.setdefault("bop_audit_report_bytes",  None)

# ─── CP (Commercial Property) session state ─────────────────────────────────
CP_SLOT_KEYS = [k for k, _, _ in CP_SLOTS]
CP_SLOT_LABELS = {k: lbl for k, lbl, _ in CP_SLOTS}
st.session_state.setdefault("cp_files",        {})      # {slot: {"name","bytes"} | {"error","names"}}
st.session_state.setdefault("cp_manual_assign", {})     # {filename: slot} for files detection couldn't place
st.session_state.setdefault("cp_mode",         "individual") # "individual" | "small_market" | "hex"
st.session_state.setdefault("cp_sm_files",     {})      # Small Market mode: SM / MM / ATA / CW
st.session_state.setdefault("cp_terr_files",   {})      # Hex / Territory (both modes)
st.session_state.setdefault("cp_sm_reset",     0)
st.session_state.setdefault("cp_terr_reset",   0)
st.session_state.setdefault("cp_upload_reset", 0)
st.session_state.setdefault("cp_save_dir",     "")
st.session_state.setdefault("cp_run_status",   "idle")  # idle | success | error
st.session_state.setdefault("cp_run_msg",      "")
st.session_state.setdefault("cp_results",      [])      # [{"market","xlsx","pdf"}]
st.session_state.setdefault("cp_pdf_status",   "idle")
st.session_state.setdefault("cp_confirm_step", "idle")
# Option values live in a plain dict mirrored from the widgets (same gotcha as
# the BOP program checkboxes: Streamlit drops key-bound widget state when the
# widget isn't rendered, e.g. while the Hex Validation mode is showing).
st.session_state.setdefault("cp_opts", {
    "sm_enabled": False, "sm_lcm": False, "sm_pmf": False, "sm_territory": False, "sm_capping": False,
    "sm_cap_min": 0.0, "sm_cap_max": 0.0, "sm_deductible": False, "sm_full_manual": False,
    "mm_enabled": False, "mm_lcm": False, "mm_pmf": False, "mm_territory": False, "mm_capping": False,
    "mm_cap_min": 0.0, "mm_cap_max": 0.0, "mm_deductible": False, "mm_full_manual": False,
    "mm_segmentation_removal": False,
})
st.session_state.setdefault("cp_hex_files",    {})      # {"HEX"|"SM"|"MM": {"name","bytes"}}
st.session_state.setdefault("cp_hex_reset",    0)
st.session_state.setdefault("cp_hex_status",   "idle")
st.session_state.setdefault("cp_hex_msg",      "")
st.session_state.setdefault("cp_hex_result",   None)

# ─── Farm CP (Farm Commercial Property) session state ───────────────────────
# One upload only: the NWAG ratebook. Kept here (not in the uploader widget, which
# Streamlit empties whenever the page is left), with what was read from it.
st.session_state.setdefault("fcp_file",         None)    # {"name","bytes","id","info"} or None
st.session_state.setdefault("fcp_cw_file",      None)    # the same, for the optional Countrywide ratebook
st.session_state.setdefault("fcp_upload_reset", 0)
st.session_state.setdefault("fcp_save_dir",     "")
st.session_state.setdefault("fcp_confirm_step", "idle")  # idle | confirm | processing | pdf_processing
st.session_state.setdefault("fcp_run_status",   "idle")  # idle | success | error
st.session_state.setdefault("fcp_run_msg",      "")
st.session_state.setdefault("fcp_result",       None)    # {"xlsx", "pdf"} of the last build
st.session_state.setdefault("fcp_pdf_status",   "idle")  # idle | success | error

# ─── Small & Middle Market session state ───────────────────────────────────
st.session_state.setdefault("file_SM",          None)
st.session_state.setdefault("file_MM",          None)
st.session_state.setdefault("file_ATA",         None)
st.session_state.setdefault("sm_save_dir",      "")
st.session_state.setdefault("sm_sched_mod",     0)
st.session_state.setdefault("sm_run_status",    "idle")
st.session_state.setdefault("sm_run_msg",       "")
# One entry per market actually built this run (SM and/or MM, each a fully
# separate xlsx/pdf) — {"market": "SM"|"MM", "xlsx": path, "pdf_target": path,
# "pdf": path|None, "pdf_status": "idle"|"success"}.
st.session_state.setdefault("sm_build_results", [])
st.session_state.setdefault("sm_pdf_status",    "idle")
st.session_state.setdefault("sm_confirm_step",  "idle")
st.session_state.setdefault("sm_upload_reset",  0)

st.session_state.setdefault("active_tool",             "rate_pages")
st.session_state.setdefault("cmp_comp_data",           None)
st.session_state.setdefault("cmp_file_ids",            (None, None))
st.session_state.setdefault("cmp_tracked_bytes",       None)
st.session_state.setdefault("cmp_tracked_filename",    None)
st.session_state.setdefault("cmp_tracked_fmt",         None)
st.session_state.setdefault("cmp_tracked_scope",       None)
st.session_state.setdefault("cmp_mass_results",        None)
st.session_state.setdefault("cmp_mass_zip_bytes",      None)
st.session_state.setdefault("cmp_mass_file_ids",       (None, None))
st.session_state.setdefault("cmp_mass_pairs_key",      None)
st.session_state.setdefault("cmp_mass_fmt",            None)
st.session_state.setdefault("cmp_mass_scope",          None)
st.session_state.setdefault("cmp_mass_save_dir",       None)
st.session_state.setdefault("cmp_mass_output_path",    "")

# ─── Excel to PDF session state ──────────────────────────────────────────────
st.session_state.setdefault("pdf_files",    [])        # [{"path": abs path, "include": bool}], in the order added
st.session_state.setdefault("pdf_tbl_ver",  0)         # bumped to redraw the file table after an edit
st.session_state.setdefault("pdf_step",     "idle")    # "idle" | "processing"
st.session_state.setdefault("pdf_job",      None)      # the options captured when Generate was clicked
st.session_state.setdefault("pdf_results",  None)      # one dict per file of the last run
st.session_state.setdefault("pdf_notice",   None)      # (kind, text) shown once after adding files
st.session_state.setdefault("pdf_last_dir", "")        # where the file / folder pickers open next
st.session_state.setdefault("pdf_run_no",   0)         # bumped after each run: fresh "OK to close Excel" tick box

# Pages reached from the sidebar's Analytics Services (not a line of business).
_SERVICE_TOOLS = ("comparator", "pdf_converter")

LOB_NAV = [("Business Auto","🚗"),
    ("Farm Auto",         "🚜"),
    ("Business Owners Policy", "🏢"),
    ("Commercial Property", "🏬"),
    ("Farm Commercial Property", "🌾"),
    ("General Liability", "⚖️"),
    ("Work Comp",         "👷"),
]
LOB_NAMES   = [l for l, _ in LOB_NAV]
if st.session_state.lob not in LOB_NAMES:     # e.g. a LOB since removed from the sidebar
    st.session_state.lob = LOB_NAMES[0]
LOB_OPTIONS = [f"{ic}  {nm}" for nm, ic in LOB_NAV]

# ─── Helpers ──────────────────────────────────────────────────────────────────
def _valid(k):
    v = st.session_state.get(f"file_{k}")
    return v is not None and "error" not in v

def n_req():    return sum(1 for k in REQUIRED if _valid(k))
def all_req():  return n_req() == len(REQUIRED)
def any_req():  return n_req() > 0
def has_ngic(): return _valid("NGIC")

# Farm Auto helpers — same shape as BA, different session keys
def _fa_valid(k):
    v = st.session_state.get(f"fa_file_{k}")
    return v is not None and "error" not in v

def n_fa_req():     return sum(1 for k in REQUIRED if _fa_valid(k))
def all_fa_req():   return n_fa_req() == len(REQUIRED)
def any_fa_req():   return n_fa_req() > 0
def has_fa_nwag():  return _fa_valid("NWAG")   # NWAG = FA state-level ratebook (equivalent of NGIC in BA)

def chip(f):
    if f:
        return f'<span class="chip-ok">&#10003; {Path(f["name"]).stem[:17]}</span>'
    return '<span class="chip-none">&#8212; none</span>'

def browse_folder():
    # Run tkinter in a separate process — calling tk.Tk() from a Streamlit
    # background thread on Windows crashes the server process entirely.
    try:
        result = subprocess.run(
            [sys.executable, "-c",
             "import tkinter as tk; from tkinter import filedialog; "
             "root=tk.Tk(); root.withdraw(); root.wm_attributes('-topmost',True); "
             "print(filedialog.askdirectory(title='Select Save Location') or '', end='')"],
            capture_output=True, text=True, timeout=120,
        )
        folder = result.stdout.strip()
        return folder or None
    except Exception:
        return None

def spacer(px=20):
    st.markdown(f"<div style='height:{px}px'></div>", unsafe_allow_html=True)


# ─── CSS ──────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&family=Libre+Baskerville:wght@700&display=swap');

/* ── tokens ── */
:root {
  --nw-blue:     #1A5DAB;
  --nw-deep:     #0D3F7A;
  --nw-lt:       #EBF2FB;
  --gold:        #C8A951;
  --gold-lt:     #EDD97A;
  --off:         #F4F7FB;
  --surface:     #FFFFFF;
  --border:      #D4DFEF;
  --text:        #0C1A35;
  --muted:       #6B7A9E;
  --ok-bg:       #EAF5EE;
  --ok-fg:       #196B38;
  --radius:      10px;
  --shadow:      0 2px 12px rgba(13,63,122,0.08);
  --content-pad: 72px;   /* ← single knob: push main content right/left */
}

/* ── kill white top gap ── */
html, body { margin:0 !important; padding:0 !important; background:var(--off) !important; }
[data-testid="stAppViewContainer"],
[data-testid="stMain"],
section.main { background:var(--off) !important; padding:0 !important; margin:0 !important; }
.block-container {
  background:var(--off) !important;
  padding: 0 var(--content-pad) 64px var(--content-pad) !important;
  margin:0 !important; max-width:100% !important;
}
.stMainBlockContainer { padding-top:0 !important; }
#MainMenu, footer,
[data-testid="stToolbar"],
[data-testid="stDecoration"],
[data-testid="stHeader"],
header { display:none !important; height:0 !important; min-height:0 !important; }
[data-testid="stVerticalBlock"] > div:first-child { padding-top:0 !important; }

/* ── sidebar shell ── */
[data-testid="stSidebar"] {
  background: #F7F9FC !important;
  border-right: 1px solid #DDE5F0 !important;
  padding: 0 !important;
}
[data-testid="stSidebar"] > div:first-child {
  padding: 0 !important;
  background: #F7F9FC !important;
}


/* ══════════════════════════════════════════════════════════════════
   SIDEBAR NAV  —  st.radio disguised as a nav menu
   Strategy: hide every Streamlit chrome element, style only the
   <label> elements.  The CHECKED state is read via aria-checked="true"
   on the <label> itself — this is set by the browser's native radio
   behaviour and is 100% reliable across Chrome / Edge / Firefox.
══════════════════════════════════════════════════════════════════ */

/* Hide the radio group label */
[data-testid="stSidebar"] [data-testid="stRadio"] > label { display:none !important; }

/* Zero out EVERY wrapper between the sidebar edge and the label */
[data-testid="stSidebar"] [data-testid="stRadio"] > div { gap:0 !important; padding:0 !important; margin:0 !important; }
[data-testid="stSidebar"] [data-testid="stRadio"] [data-baseweb="radio"] { margin:0 !important; padding:0 !important; width:100% !important; }
[data-testid="stSidebar"] [data-testid="stRadio"] [data-baseweb="radio"] > div { margin:0 !important; padding:0 !important; width:100% !important; }
[data-testid="stSidebar"] [data-testid="stRadio"] > div > div { margin:0 !important; padding:0 !important; width:100% !important; }

/* Hide the actual circle dot */
[data-testid="stSidebar"] [data-testid="stRadio"] label > div:first-child { display:none !important; }

/* ── base style for every nav label ── */
[data-testid="stSidebar"] [data-testid="stRadio"] label {
  display: flex !important;
  align-items: center !important;
  gap: 10px !important;
  width: 100% !important;
  min-width: 100% !important;
  margin: 0 !important;
  padding: 13px 20px !important;
  border-radius: 0 !important;
  cursor: pointer !important;
  font-size: 13px !important;
  font-family: 'Inter', sans-serif !important;
  font-weight: 500 !important;
  color: #566278 !important;
  background: transparent !important;
  border: none !important;
  border-left: 3px solid transparent !important;
  transition: background 0.14s ease, color 0.14s ease !important;
  user-select: none !important;
  box-sizing: border-box !important;
}

/* ── hover ── */
[data-testid="stSidebar"] [data-testid="stRadio"] label:hover {
  background: #EBF2FB !important;
  color: #0D3F7A !important;
  border-left: 3px solid #A8C4E8 !important;
}

/* ── SELECTED item — full-width blue row, every selector variant ── */

/* 1. aria-checked on label (Streamlit >= 1.28) */
[data-testid="stSidebar"] [data-testid="stRadio"] label[aria-checked="true"] {
  background: linear-gradient(90deg, #1A5DAB 0%, #0D3F7A 100%) !important;
  color: #FFFFFF !important;
  font-weight: 700 !important;
  border-left: 3px solid #EDD97A !important;
  box-shadow: none !important;
}
[data-testid="stSidebar"] [data-testid="stRadio"] label[aria-checked="true"]:hover {
  background: linear-gradient(90deg, #1A5DAB 0%, #0D3F7A 100%) !important;
  color: #FFFFFF !important;
}
            
/* Container div — zero all spacing */
[data-testid="stSidebar"] [data-testid="stImage"]        { margin:0; padding:0; line-height:0; }
[data-testid="stSidebar"] [data-testid="stImage"] > div  { margin:0; padding:0; }

/* The img itself gets the breathing room via padding instead */
[data-testid="stSidebar"] [data-testid="stImage"] img    { display:block; padding:16px 20px 12px; margin:0; }

/* 2. checked input sibling */
[data-testid="stSidebar"] [data-testid="stRadio"] input[type="radio"]:checked ~ div,
[data-testid="stSidebar"] [data-testid="stRadio"] input[type="radio"]:checked + div {
  background: linear-gradient(90deg, #1A5DAB 0%, #0D3F7A 100%) !important;
  color: #FFFFFF !important;
  font-weight: 700 !important;
}

/* 3. data-checked attribute (BaseWeb / older Streamlit) */
[data-testid="stSidebar"] [data-testid="stRadio"] label[data-checked="true"] {
  background: linear-gradient(90deg, #1A5DAB 0%, #0D3F7A 100%) !important;
  color: #FFFFFF !important;
  font-weight: 700 !important;
  border-left: 3px solid #EDD97A !important;
}

/* 4. BaseWeb checked state on the radio wrapper */
[data-testid="stSidebar"] [data-testid="stRadio"] [data-baseweb="radio"][aria-checked="true"] label,
[data-testid="stSidebar"] [data-testid="stRadio"] [data-checked="true"] label {
  background: linear-gradient(90deg, #1A5DAB 0%, #0D3F7A 100%) !important;
  color: #FFFFFF !important;
  font-weight: 700 !important;
  border-left: 3px solid #EDD97A !important;
}

/* ── collapse button in sidebar ── */
[data-testid="stSidebar"] [data-testid="stButton"] button {
  background: #ECF0F7 !important;
  border: 1px solid #D0D9E8 !important;
  color: #3A4D6B !important;
  border-radius: 7px !important;
  font-size: 11px !important;
  font-weight: 600 !important;
  letter-spacing: 0.3px !important;
  padding: 7px 14px !important;
  transition: background 0.13s, color 0.13s !important;
}
[data-testid="stSidebar"] [data-testid="stButton"] button:hover {
  background: #DAE2EF !important;
  color: #0D3F7A !important;
}

/* ── HEADER ── */
.nw-header {
  background: var(--nw-blue);
  margin: 0 calc(-1 * var(--content-pad));
  padding: 0 var(--content-pad);
  display: flex; align-items: center; justify-content: space-between;
  height: 64px;
  box-shadow: 0 2px 16px rgba(13,63,122,0.22);
  position: relative; z-index: 100;
}
.nw-header-left { display:flex; align-items:center; gap:14px; }
.nw-eagle {
  width:32px; height:32px;
  background:rgba(255,255,255,0.15);
  border:1px solid rgba(255,255,255,0.22);
  border-radius:7px;
  display:flex; align-items:center; justify-content:center; font-size:17px;
}
.nw-brand      { font-family:'Libre Baskerville',serif; font-size:16px; color:#fff; }
.nw-brand span { color:var(--gold-lt); }
.nw-sep        { width:1px; height:18px; background:rgba(255,255,255,0.18); }
.nw-pgname     { font-size:12px; font-weight:500; color:rgba(255,255,255,0.68); }
.nw-right      { font-size:10px; color:rgba(255,255,255,0.32); letter-spacing:1.2px; text-transform:uppercase; }
.gold-line {
  height:3px;
  background:linear-gradient(90deg,var(--gold) 0%,var(--gold-lt) 45%,transparent 100%);
  margin:0 calc(-1 * var(--content-pad)) 32px;
}

/* ── section label ── */
.sec-label {
  font-size:10px; font-weight:700; letter-spacing:2.2px; text-transform:uppercase;
  color:var(--nw-blue); display:flex; align-items:center; gap:10px; margin:0 0 16px;
}
.sec-label::after { content:''; flex:1; height:1px; background:var(--border); }

/* ── field helpers ── */
.f-label { font-size:10px; font-weight:700; letter-spacing:1.8px; text-transform:uppercase; color:var(--nw-blue); margin:0 0 8px; }
.f-hint  { font-size:10px; color:var(--muted); margin:5px 0 0; }
.f-ok    { font-size:10px; color:var(--ok-fg); margin:5px 0 0; }

/* ── chips ── */
.chip-ok   { display:inline-flex; align-items:center; gap:4px; background:var(--ok-bg); border:1px solid #9ECDB0; border-radius:5px; padding:2px 8px; font-size:10px; color:var(--ok-fg); font-weight:600; max-width:100%; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
.chip-none { display:inline-flex; align-items:center; gap:4px; border:1px dashed var(--border); border-radius:5px; padding:2px 8px; font-size:10px; color:var(--muted); }

/* ── file uploader (multi-file drop zone) ── */
[data-testid="stFileUploader"] { background:var(--surface) !important; border:2px dashed var(--border) !important; border-radius:10px !important; transition:border-color 0.18s !important; }
[data-testid="stFileUploader"]:hover { border-color:var(--nw-blue) !important; }
[data-testid="stFileUploader"] section { padding:20px 16px !important; }
[data-testid="stFileUploaderDropzoneInstructions"] > div > span { font-size:12px !important; color:var(--muted) !important; }
[data-testid="stFileUploaderDropzoneInstructions"] > div > small { font-size:10px !important; color:var(--border) !important; }
[data-testid="stFileUploaderDropzone"] { padding:0 !important; }
[data-testid="stFileUploaderDropzone"] > div { flex-direction:column !important; align-items:center !important; gap:8px !important; }
[data-testid="stFileUploaderDropzone"] button { font-size:11px !important; font-weight:600 !important; padding:7px 18px !important; border-radius:6px !important; min-height:unset !important; background:var(--nw-blue) !important; color:#fff !important; border:none !important; }
[data-testid="stFileUploaderDropzone"] button:hover { background:var(--nw-deep) !important; }
[data-testid="stFileUploadedFile"] { padding:3px 8px !important; font-size:10px !important; }

/* ── assignment table ── */
.assign-wrap { border:1px solid var(--border); border-radius:var(--radius); background:var(--surface); margin-top:14px; overflow:hidden; box-shadow:var(--shadow); }
.assign-hdr  { display:flex; justify-content:space-between; align-items:center; padding:9px 16px; background:var(--off); border-bottom:1px solid var(--border); font-size:9px; font-weight:700; letter-spacing:2px; text-transform:uppercase; color:var(--muted); }
.arow        { display:grid; grid-template-columns:120px 1fr 28px; align-items:center; padding:8px 16px; border-bottom:1px solid var(--border); gap:12px; }
.arow:last-child { border-bottom:none; }
.arow-ok    { background:var(--surface); }
.arow-empty { background:var(--surface); }
.arow-error { background:#FFF5F5; }
.aco        { font-size:11px; font-weight:700; color:var(--text); display:flex; align-items:center; gap:5px; flex-wrap:wrap; }
.afile      { font-size:11px; color:var(--muted); white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
.afile-assigned { color:var(--text) !important; }
.afile-err  { color:#C8102E !important; font-size:10px; }
.astat      { font-size:12px; font-weight:700; text-align:right; }
.astat-ok   { color:var(--ok-fg); }
.astat-empty{ color:var(--border); font-weight:400; }
.astat-err  { color:#C8102E; }
.ab-req     { display:inline-block; background:#FEE8E8; color:#C8102E; border:1px solid #F5C0C0; border-radius:3px; font-size:8px; font-weight:700; letter-spacing:0.5px; text-transform:uppercase; padding:1px 5px; line-height:1.5; }
.ab-opt     { display:inline-block; background:var(--nw-lt); color:var(--nw-blue); border:1px solid var(--border); border-radius:3px; font-size:8px; font-weight:600; letter-spacing:0.5px; text-transform:uppercase; padding:1px 5px; line-height:1.5; }

/* ── widget labels ── */
label[data-testid="stWidgetLabel"] p { font-size:10px !important; font-weight:700 !important; letter-spacing:1.5px !important; text-transform:uppercase !important; color:var(--nw-blue) !important; margin-bottom:4px !important; }

/* ── inputs ── */
[data-testid="stTextInput"] input,
[data-testid="stNumberInput"] input { border:1.5px solid var(--border) !important; border-radius:7px !important; background:var(--surface) !important; font-family:'Inter',sans-serif !important; font-size:13px !important; color:var(--text) !important; padding:9px 12px !important; }
[data-testid="stTextInput"] input:focus,
[data-testid="stNumberInput"] input:focus { border-color:var(--nw-blue) !important; box-shadow:0 0 0 3px rgba(26,93,171,0.10) !important; outline:none !important; }

/* ── slider ── */
[data-testid="stSlider"] { padding:4px 0 !important; }
[data-baseweb="slider"] div[role="slider"] { background:var(--nw-blue) !important; border:2px solid #fff !important; box-shadow:0 0 0 2px var(--nw-blue) !important; width:18px !important; height:18px !important; }
[data-baseweb="slider"] div[role="progressbar"] { background:var(--nw-blue) !important; }

/* ── expander ── */
[data-testid="stExpander"] { border:1px solid var(--border) !important; border-radius:var(--radius) !important; background:var(--surface) !important; box-shadow:var(--shadow) !important; margin-bottom:0 !important; }
details summary { font-family:'Inter',sans-serif !important; font-size:10px !important; font-weight:700 !important; letter-spacing:2px !important; text-transform:uppercase !important; color:var(--nw-blue) !important; padding:13px 20px !important; }
details[open] summary { border-bottom:1px solid var(--border); }

/* ── readiness card ── */
.rdy-card  { border:1px solid var(--border); border-radius:var(--radius); background:var(--surface); padding:8px 16px 4px; margin-bottom:22px; }
.rdy-row   { display:flex; align-items:flex-start; gap:11px; padding:11px 0; border-bottom:1px solid var(--border); }
.rdy-row:last-child { border-bottom:none; padding-bottom:6px; }
.rdy-dot   { width:22px; height:22px; border-radius:50%; display:flex; align-items:center; justify-content:center; font-size:11px; font-weight:700; flex-shrink:0; margin-top:1px; }
.dot-ok    { background:var(--ok-bg); color:var(--ok-fg); }
.dot-wait  { background:var(--nw-lt); color:var(--nw-blue); }
.rdy-title { font-size:12px; font-weight:600; color:var(--text); line-height:1.4; }
.rdy-sub   { font-size:10px; color:var(--muted); margin-top:2px; }

/* ── run button ── */
div.btn-ready > div > button { background:linear-gradient(135deg,var(--nw-deep) 0%,var(--nw-blue) 100%) !important; color:#fff !important; border:none !important; border-radius:9px !important; font-weight:700 !important; font-size:13px !important; letter-spacing:0.5px !important; padding:13px 28px !important; width:100% !important; box-shadow:0 4px 18px rgba(13,63,122,0.28) !important; transition:all 0.18s !important; }
div.btn-ready > div > button:hover { background:linear-gradient(135deg,#0a2f5e 0%,var(--nw-deep) 100%) !important; box-shadow:0 7px 26px rgba(13,63,122,0.36) !important; transform:translateY(-1px) !important; }
div.btn-wait  > div > button { background:var(--border) !important; color:var(--muted) !important; border:none !important; border-radius:9px !important; font-weight:600 !important; font-size:13px !important; padding:13px 28px !important; width:100% !important; box-shadow:none !important; }

/* ── secondary button ── */
.stButton > button[kind="secondary"] { background:transparent !important; color:var(--nw-blue) !important; border:1.5px solid var(--border) !important; border-radius:7px !important; font-size:11px !important; font-weight:500 !important; }
.stButton > button[kind="secondary"]:hover { border-color:var(--nw-blue) !important; background:var(--nw-lt) !important; }

[data-testid="stAlert"] { border-radius:8px !important; font-size:12px !important; }
[data-testid="column"]  { padding:0 6px !important; }

/* ── inline warning box ── */
.warn-box {
  border:1.5px solid #EDD97A; border-radius:10px; background:#FFFDF5;
  padding:16px 20px; margin-top:12px;
  box-shadow:0 2px 10px rgba(200,169,81,0.10);
}
.warn-box .wb-head { display:flex; align-items:center; gap:8px; margin-bottom:8px; }
.warn-box .wb-icon { font-size:18px; }
.warn-box .wb-title { font-size:13px; font-weight:700; color:#0C1A35; }
.warn-box .wb-body { font-size:11px; color:#6B7A9E; line-height:1.6; margin:0 0 4px; }

/* ── inline spinner ── */
.inline-loader { display:flex; align-items:center; gap:14px; padding:18px 20px; margin-top:12px;
  border:1.5px solid var(--border); border-radius:10px; background:var(--surface); }
.spin-ring {
  width:28px; height:28px; border:3px solid rgba(26,93,171,0.15);
  border-top:3px solid #1A5DAB; border-radius:50%; flex-shrink:0;
  animation: spin 0.8s linear infinite;
}
@keyframes spin { to { transform: rotate(360deg); } }
.loader-label { font-family:'Inter',sans-serif; font-size:12px; font-weight:600; color:var(--nw-blue); }
.loader-sub   { font-family:'Inter',sans-serif; font-size:10px; color:var(--muted); margin-top:2px; }

/* ── coming soon ── */
.coming-soon { display:flex; flex-direction:column; align-items:center; justify-content:center; padding:80px 32px; background:var(--surface); border:1px solid var(--border); border-radius:var(--radius); text-align:center; margin-top:24px; }
.coming-soon .cs-icon  { font-size:52px; margin-bottom:16px; }
.coming-soon .cs-title { font-family:'Libre Baskerville',serif; font-size:22px; font-weight:700; color:var(--nw-deep); margin-bottom:8px; }
.coming-soon .cs-sub   { font-size:13px; color:var(--muted); max-width:380px; line-height:1.6; }
.coming-soon .cs-tag   { margin-top:20px; display:inline-block; background:var(--nw-lt); color:var(--nw-blue); border:1px solid var(--border); border-radius:20px; font-size:10px; font-weight:700; letter-spacing:1.5px; text-transform:uppercase; padding:5px 14px; }

/* ── inline radio (sched mode toggle) ── */
[data-testid="stRadio"][aria-label="sched_mode_pick"] > div,
div:has(> [data-testid="stRadio"] > div > [data-baseweb="radio"]:first-child) {
  gap:0 !important;
}
/* Per-state schedule rating grid container */
.sched-state-grid { border:1px solid var(--border); border-top:none; border-radius:0 0 8px 8px; overflow:hidden; }

/* ── multi-state progress card ── */
.multi-progress-card { display:flex; align-items:center; gap:14px; padding:14px 18px; border:1.5px solid var(--border); border-radius:10px; background:var(--surface); margin-top:10px; }
.mp-label { font-size:9px; font-weight:700; letter-spacing:1.8px; text-transform:uppercase; color:var(--muted); flex-shrink:0; }
.mp-state { font-size:15px; font-weight:700; color:var(--nw-deep); flex:1; }
.mp-count { font-size:11px; color:var(--muted); flex-shrink:0; }

/* ══════════════════════════════════════════════════════════════════
   SIDEBAR SERVICES NAV BUTTON  (Tracked Pages)
══════════════════════════════════════════════════════════════════ */
[data-testid="stSidebar"] .svc-btn-wrap > div > button {
  display: flex !important; align-items: center !important; gap: 10px !important;
  width: 100% !important; padding: 13px 20px !important; border-radius: 0 !important;
  font-size: 13px !important; font-family: 'Inter', sans-serif !important;
  font-weight: 500 !important; color: #566278 !important;
  background: transparent !important; border: none !important;
  border-left: 3px solid transparent !important; box-shadow: none !important;
  text-align: left !important; justify-content: flex-start !important;
  transition: background 0.14s ease, color 0.14s ease !important;
}
[data-testid="stSidebar"] .svc-btn-wrap > div > button:hover {
  background: #EBF2FB !important; color: #0D3F7A !important;
  border-left: 3px solid #A8C4E8 !important;
}
[data-testid="stSidebar"] .svc-active > div > button {
  background: linear-gradient(90deg,#1A5DAB 0%,#0D3F7A 100%) !important;
  color: #FFFFFF !important; font-weight: 700 !important;
  border-left: 3px solid #EDD97A !important;
}
[data-testid="stSidebar"] .svc-active > div > button:hover {
  background: linear-gradient(90deg,#1A5DAB 0%,#0D3F7A 100%) !important;
  color: #FFFFFF !important;
}

/* ══════════════════════════════════════════════════════════════════
   TRACKED PAGES COMPARATOR  — styles use app.py design tokens
══════════════════════════════════════════════════════════════════ */

/* ── Service badge ── */
.svc-badge {
  display:inline-flex; align-items:center; gap:6px;
  background:var(--nw-lt); color:var(--nw-blue);
  border:1px solid var(--border); border-radius:20px;
  font-size:9px; font-weight:700; letter-spacing:1.5px; text-transform:uppercase;
  padding:4px 12px; margin-top:6px;
}

/* ── Metric cards grid ── */
.cmp-metric-grid { display:flex; gap:12px; flex-wrap:wrap; margin:14px 0; }
.cmp-metric-card {
  flex:1 1 110px; background:var(--surface); border-radius:var(--radius);
  padding:14px 12px 12px; border:1px solid var(--border);
  text-align:center; box-shadow:var(--shadow);
}
.cmp-metric-val   { font-family:'Libre Baskerville',serif; font-size:1.8rem; font-weight:700; line-height:1.1; }
.cmp-metric-label { font-size:10px; color:var(--muted); text-transform:uppercase; letter-spacing:0.8px; margin-top:4px; }

/* ── Sheet pill tags ── */
.cmp-pills {
  display:flex; flex-wrap:wrap; gap:8px;
  padding:12px 14px; background:var(--off);
  border:1px solid var(--border); border-radius:var(--radius); margin:10px 0 14px;
}
.cmp-pill {
  padding:4px 14px; border-radius:20px; font-size:12px;
  font-weight:600; border:1.5px solid; cursor:default;
  display:inline-flex; align-items:center; gap:5px; font-family:'Inter',sans-serif;
}
.cmp-pill-unchanged { background:#EBF2FB; color:#0D3F7A; border-color:#A8C4E8; }
.cmp-pill-new       { background:#D1FAE5; color:#065f46; border-color:#10b981; }
.cmp-pill-deleted   { background:#fee2e2; color:#991b1b; border-color:#ef4444; }
.cmp-pill-modified  { background:#FFF8E7; color:#78350f; border-color:var(--gold); }

/* ── Legend ── */
.cmp-legend { display:flex; flex-wrap:wrap; gap:16px; margin:8px 0 12px; }
.cmp-legend-item { display:flex; align-items:center; gap:7px; font-size:12px; color:var(--text); }
.cmp-legend-dot  { width:14px; height:14px; border-radius:4px; flex-shrink:0; }

/* ── Diff table ── */
.cmp-diff-wrap {
  overflow-x:auto; border-radius:var(--radius);
  border:1px solid var(--border); box-shadow:var(--shadow);
  max-height:500px; overflow-y:auto;
}
table.cmp-diff { border-collapse:collapse; width:100%; font-size:12px; white-space:nowrap; font-family:'Inter',sans-serif; }
table.cmp-diff thead th {
  background:var(--nw-deep); color:white;
  padding:8px 12px; font-weight:600; text-align:left;
  position:sticky; top:0; z-index:2;
  border-right:1px solid rgba(255,255,255,0.1);
}
table.cmp-diff thead th:first-child { width:40px; text-align:center; }
table.cmp-diff tbody td {
  padding:6px 12px; border-bottom:1px solid #f0f2f5; border-right:1px solid #f0f2f5;
  vertical-align:top; max-width:240px; overflow:hidden; text-overflow:ellipsis;
}
table.cmp-diff tbody tr:hover td { filter:brightness(0.97); }
.cmp-r-added   td { background:#ecfdf5 !important; }
.cmp-r-deleted td { background:#fef2f2 !important; }
.cmp-c-changed { background:#FFFBEB !important; }
.cmp-c-added   { background:#ecfdf5 !important; }
.cmp-c-deleted { background:#fef2f2 !important; }
.cmp-rn { color:#9ca3af; font-size:10px; text-align:center; user-select:none; }
.cmp-val-old  { text-decoration:line-through; color:#dc2626; font-size:10px; display:block; line-height:1.3; }
.cmp-val-new  { color:#16a34a; font-size:11px; display:block; font-weight:600; line-height:1.4; }
.cmp-val-only { font-size:12px; }

/* ── Info / instruction box  — uses app.py gold accent ── */
.cmp-info-box {
  background:var(--nw-lt); border-left:4px solid var(--nw-blue);
  padding:14px 16px; border-radius:0 var(--radius) var(--radius) 0; margin:8px 0;
  font-size:13px; line-height:1.7; color:var(--text);
}
.cmp-info-box ol, .cmp-info-box ul { margin:6px 0 0; padding-left:20px; }
.cmp-info-box strong { color:var(--nw-deep); }

/* ── upload label inside comparator ── */
.cmp-upload-label { font-size:11px; font-weight:700; letter-spacing:1.5px; text-transform:uppercase; color:var(--nw-blue); margin-bottom:6px; display:block; }

/* ── Truncation note ── */
.cmp-truncation-note { text-align:center; padding:8px 12px; color:var(--muted); font-style:italic; font-size:12px; background:var(--off); }

/* ── BOP program checkbox grid — labels must never wrap mid-word, no
   matter how narrow the column gets (e.g. many programs on one row) ── */
.bop-prog-grid [data-testid="stCheckbox"] label { white-space:nowrap; }
.bop-prog-grid [data-testid="stCheckbox"] label p { white-space:nowrap; overflow:visible; }
</style>
""", unsafe_allow_html=True)


# ─── SIDEBAR ──────────────────────────────────────────────────────────────────
with st.sidebar:

    st.image("Nationwide-logo.png",  width=200)

    # # Logo
    st.markdown("""
    <div style="padding:16px 20px 6px; font-size:8px; font-weight:700;
                letter-spacing:2.8px; text-transform:uppercase; color:#9BAABF;">
      Line of Business
    </div>
    """, unsafe_allow_html=True)

    # ── LOB navigation ──
    # st.radio is the correct widget: it has persistent checked state that the
    # browser maintains natively via aria-checked on the label element.
    # CSS selector  label[aria-checked="true"]  always works — no class names,
    # no JS, no Streamlit internals.  This is the only reliable approach.
    current_idx = LOB_NAMES.index(st.session_state.lob) if st.session_state.lob in LOB_NAMES else 0

    # When in comparator mode, deselect the radio (index=None) so that clicking
    # the already-active LOB still registers as a new selection and triggers a rerun.
    _radio_idx = None if st.session_state.active_tool in _SERVICE_TOOLS else current_idx

    chosen = st.radio(
        "lob_selector",
        options=LOB_OPTIONS,
        index=_radio_idx,
        key="lob_radio",
        label_visibility="collapsed",
    )

    # Derive the plain LOB name from the chosen option label
    if chosen is not None:
        chosen_lob = LOB_NAMES[LOB_OPTIONS.index(chosen)]
        if chosen_lob != st.session_state.lob or st.session_state.active_tool in _SERVICE_TOOLS:
            st.session_state.lob         = chosen_lob
            st.session_state.run_status  = "idle"
            st.session_state.active_tool = "rate_pages"
            st.rerun()

    # JS: style active label AND fix all parent wrapper widths/margins
    _active = st.session_state.lob
    st.markdown(f"""
    <script>
    (function highlight() {{
      var active = {repr(_active)};
      var sidebar = window.parent.document.querySelector('[data-testid="stSidebar"]');
      if (!sidebar) return;

      // Zero out every wrapper div inside the radio group so nothing clips the label
      var radio = sidebar.querySelector('[data-testid="stRadio"]');
      if (radio) {{
        radio.querySelectorAll('div').forEach(function(d) {{
          d.style.setProperty('padding', '0', 'important');
          d.style.setProperty('margin', '0', 'important');
          d.style.setProperty('width', '100%', 'important');
          d.style.setProperty('max-width', '100%', 'important');
          d.style.setProperty('box-sizing', 'border-box', 'important');
        }});
      }}

      var labels = sidebar.querySelectorAll('[data-testid="stRadio"] label');
      labels.forEach(function(lbl) {{
        // Also fix the label's own parent chain
        var el = lbl.parentElement;
        while (el && el !== radio) {{
          el.style.setProperty('padding', '0', 'important');
          el.style.setProperty('margin', '0', 'important');
          el.style.setProperty('width', '100%', 'important');
          el = el.parentElement;
        }}

        var txt = lbl.innerText || lbl.textContent || '';
        // exact name (icon removed): "Farm Commercial Property" also contains "Commercial Property"
        if (txt.trim().replace(/^\S+\s+/, '') === active) {{
          lbl.style.setProperty('background', 'linear-gradient(90deg,#1A5DAB 0%,#0D3F7A 100%)', 'important');
          lbl.style.setProperty('color', '#FFFFFF', 'important');
          lbl.style.setProperty('font-weight', '700', 'important');
          lbl.style.setProperty('border-left', '3px solid #EDD97A', 'important');
          lbl.style.setProperty('width', '100%', 'important');
          lbl.style.setProperty('min-width', '100%', 'important');
          lbl.style.setProperty('margin', '0', 'important');
          lbl.style.setProperty('border-radius', '0', 'important');
          lbl.style.setProperty('box-sizing', 'border-box', 'important');
          lbl.style.setProperty('padding', '13px 20px', 'important');
        }} else {{
          lbl.style.removeProperty('background');
          lbl.style.removeProperty('color');
          lbl.style.removeProperty('font-weight');
          lbl.style.removeProperty('border-left');
        }}
      }});
    }})();
    setTimeout(highlight, 150);
    setTimeout(highlight, 400);

    function highlight() {{
      var active = {repr(_active)};
      var sidebar = window.parent.document.querySelector('[data-testid="stSidebar"]');
      if (!sidebar) return;
      var radio = sidebar.querySelector('[data-testid="stRadio"]');
      if (radio) {{
        radio.querySelectorAll('div').forEach(function(d) {{
          d.style.setProperty('padding', '0', 'important');
          d.style.setProperty('margin', '0', 'important');
          d.style.setProperty('width', '100%', 'important');
          d.style.setProperty('max-width', '100%', 'important');
          d.style.setProperty('box-sizing', 'border-box', 'important');
        }});
      }}
      var labels = sidebar ? sidebar.querySelectorAll('[data-testid="stRadio"] label') : [];
      labels.forEach(function(lbl) {{
        var el = lbl.parentElement;
        while (el && el !== radio) {{
          el.style.setProperty('padding', '0', 'important');
          el.style.setProperty('margin', '0', 'important');
          el.style.setProperty('width', '100%', 'important');
          el = el.parentElement;
        }}
        var txt = lbl.innerText || lbl.textContent || '';
        // exact name (icon removed): "Farm Commercial Property" also contains "Commercial Property"
        if (txt.trim().replace(/^\S+\s+/, '') === active) {{
          lbl.style.setProperty('background', 'linear-gradient(90deg,#1A5DAB 0%,#0D3F7A 100%)', 'important');
          lbl.style.setProperty('color', '#FFFFFF', 'important');
          lbl.style.setProperty('font-weight', '700', 'important');
          lbl.style.setProperty('border-left', '3px solid #EDD97A', 'important');
          lbl.style.setProperty('width', '100%', 'important');
          lbl.style.setProperty('min-width', '100%', 'important');
          lbl.style.setProperty('margin', '0', 'important');
          lbl.style.setProperty('border-radius', '0', 'important');
          lbl.style.setProperty('box-sizing', 'border-box', 'important');
          lbl.style.setProperty('padding', '13px 20px', 'important');
        }} else {{
          lbl.style.removeProperty('background');
          lbl.style.removeProperty('color');
          lbl.style.removeProperty('font-weight');
          lbl.style.removeProperty('border-left');
        }}
      }});
    }}
    </script>
    """, unsafe_allow_html=True)

    # ── Analytics Services section ────────────────────────────────────────────
    st.markdown("""
    <div style="margin:20px 20px 0; border-top:1px solid #DDE5F0; padding-top:12px;">
      <div style="font-size:8px;font-weight:700;letter-spacing:2.8px;text-transform:uppercase;color:#9BAABF;margin-bottom:4px;">
        Analytics Services
      </div>
    </div>
    """, unsafe_allow_html=True)

    _is_cmp = st.session_state.active_tool == "comparator"
    st.markdown(f'<div class="svc-btn-wrap {"svc-active" if _is_cmp else "svc-inactive"}">', unsafe_allow_html=True)
    if st.button("📊  Tracked Pages", key="btn_tracked_pages", use_container_width=True):
        st.session_state.active_tool = "comparator"
        st.rerun()
    st.markdown('</div>', unsafe_allow_html=True)

    _is_pdf = st.session_state.active_tool == "pdf_converter"
    st.markdown(f'<div class="svc-btn-wrap {"svc-active" if _is_pdf else "svc-inactive"}">', unsafe_allow_html=True)
    if st.button("📄  Excel to PDF", key="btn_pdf_converter", use_container_width=True):
        st.session_state.active_tool = "pdf_converter"
        st.rerun()
    st.markdown('</div>', unsafe_allow_html=True)


# ─── HEADER ───────────────────────────────────────────────────────────────────
active_lob  = st.session_state.lob
active_tool = st.session_state.active_tool
if active_tool != "pdf_converter":
    st.session_state._pdf_on_page = False      # Excel to PDF puts its options back on return
if active_tool in _SERVICE_TOOLS or active_lob != "Farm Commercial Property":
    st.session_state._fcp_on_page = False      # Farm CP resets its uploader state on return

LOB_ICONS = {"Business Auto":"🚗","General Liability":"⚖️","Farm Auto":"🚜","Work Comp":"👷","Business Owners Policy":"🏢","Commercial Property":"🏬","Farm Commercial Property":"🌾"}
LOB_SUBS  = {
    "Business Auto":     "Upload proposed ratebooks &nbsp;&middot;&nbsp; Configure options &nbsp;&middot;&nbsp; Generate output",
    "General Liability": "General Liability rate page configuration",
    "Farm Auto":         "Farm Auto rate page configuration",
    "Work Comp":         "Work Comp rate page configuration",
    "Business Owners Policy": "All Programs rate page configuration",
    "Commercial Property": "Upload ratebooks &nbsp;&middot;&nbsp; Choose Small / Middle Market contents &nbsp;&middot;&nbsp; Generate output",
    "Farm Commercial Property": "Upload the NWAG ratebook (and Countrywide, if needed) &nbsp;&middot;&nbsp; Generate output",
}

if active_tool == "comparator":
    st.markdown("""
    <div class="nw-header">
      <div class="nw-header-left">
        <div class="nw-eagle">📊</div>
        <div class="nw-brand">Nationwide <span>Insurance</span></div>
        <div class="nw-sep"></div>
        <div class="nw-pgname">📊 &nbsp;Tracked Pages &middot; Rate Change Analysis</div>
      </div>
      <div class="nw-right">BA &nbsp;&middot;&nbsp; Analytics &nbsp;&middot;&nbsp; Internal Tool</div>
    </div>
    <div class="gold-line"></div>
    """, unsafe_allow_html=True)
    h1, _ = st.columns([3, 1])
    with h1:
        st.markdown("""
        <p style="font-family:'Libre Baskerville',serif;font-size:25px;font-weight:700;
                  color:#0D3F7A;margin:0 0 5px;">Compare Rate Pages</p>
        <p style="font-size:13px;color:#6B7A9E;margin:0;">
          Upload current &amp; proposed rate pages &nbsp;&middot;&nbsp; Detect cell-level changes &nbsp;&middot;&nbsp; Generate tracked Excel reports
        </p>
        """, unsafe_allow_html=True)
elif active_tool == "pdf_converter":
    st.markdown("""
    <div class="nw-header">
      <div class="nw-header-left">
        <div class="nw-eagle">📄</div>
        <div class="nw-brand">Nationwide <span>Insurance</span></div>
        <div class="nw-sep"></div>
        <div class="nw-pgname">📄 &nbsp;Excel to PDF &middot; Batch Converter</div>
      </div>
      <div class="nw-right">BA &nbsp;&middot;&nbsp; Analytics &nbsp;&middot;&nbsp; Internal Tool</div>
    </div>
    <div class="gold-line"></div>
    """, unsafe_allow_html=True)
    h1, _ = st.columns([3, 1])
    with h1:
        st.markdown("""
        <p style="font-family:'Libre Baskerville',serif;font-size:25px;font-weight:700;
                  color:#0D3F7A;margin:0 0 5px;">Convert Excel to PDF</p>
        <p style="font-size:13px;color:#6B7A9E;margin:0;">
          Pick any number of workbooks &nbsp;&middot;&nbsp; Printed exactly as Excel lays them out &nbsp;&middot;&nbsp; Compressed without losing quality
        </p>
        """, unsafe_allow_html=True)
else:
    st.markdown(f"""
    <div class="nw-header">
      <div class="nw-header-left">
        <div class="nw-eagle">📋</div>
        <div class="nw-brand">Nationwide <span>Insurance</span></div>
        <div class="nw-sep"></div>
        <div class="nw-pgname">{LOB_ICONS[active_lob]} &nbsp;{active_lob} &middot; Rate Page Builder</div>
      </div>
      <div class="nw-right">BA &nbsp;&middot;&nbsp; Analytics &nbsp;&middot;&nbsp; Internal Tool</div>
    </div>
    <div class="gold-line"></div>
    """, unsafe_allow_html=True)

    # Page heading
    h1, h2 = st.columns([3, 1])
    with h1:
        st.markdown(f"""
        <p style="font-family:'Libre Baskerville',serif;font-size:25px;font-weight:700;
                  color:#0D3F7A;margin:0 0 5px;">Build {active_lob} Rate Pages</p>
        <p style="font-size:13px;color:#6B7A9E;margin:0;">{LOB_SUBS[active_lob]}</p>
        """, unsafe_allow_html=True)
    with h2:
        if active_lob in ("Business Auto", "Farm Auto", "Commercial Property", "Farm Commercial Property"):
            if active_lob == "Farm Auto":
                nr = n_fa_req()
            elif active_lob == "Commercial Property":
                nr = sum(1 for v in {**(st.session_state.cp_sm_files if st.session_state.cp_mode == "small_market" else st.session_state.cp_files), **st.session_state.cp_terr_files}.values() if "error" not in v)
            elif active_lob == "Farm Commercial Property":
                nr = int(st.session_state.fcp_file is not None)
            else:
                nr = n_req()
            tot = {"Commercial Property": 8, "Farm Commercial Property": 1}.get(active_lob, len(REQUIRED)); pct = int(nr/tot*100)
            fg = "#196B38" if nr == tot else "#1A5DAB"
            st.markdown(f"""
            <div style="text-align:right;padding-top:4px;">
              <div style="font-size:10px;color:#6B7A9E;letter-spacing:1.5px;text-transform:uppercase;margin-bottom:5px;">Uploaded Files</div>
              <div style="font-size:28px;font-weight:700;color:{fg};line-height:1;font-family:'Libre Baskerville',serif;">
                {nr}<span style="font-size:13px;font-weight:400;color:#6B7A9E;">/{tot}</span>
              </div>
              <div style="background:#D4DFEF;border-radius:3px;height:3px;margin-top:8px;overflow:hidden;">
                <div style="width:{pct}%;height:100%;background:linear-gradient(90deg,#0D3F7A,#1A5DAB);border-radius:3px;"></div>
              </div>
            </div>""", unsafe_allow_html=True)

spacer(28)


# ─── BUSINESS AUTO ────────────────────────────────────────────────────────────
if active_tool in _SERVICE_TOOLS:
    pass  # handled below after all helper functions are defined

elif active_lob == "Business Auto":

    DETECT_ORDER = ["HICNJ", "CCMIC", "NICOF", "NWAG", "NACO", "NAFF", "NGIC", "MM", "CW"]

    # MM is only 2 chars so a plain substring check causes false positives
    # (e.g. "commercial" contains "mm").  Require a delimiter on both sides:
    #   before MM : space | hyphen | underscore | plus
    #   after  MM : space | hyphen | underscore | plus | dot  (dot catches ".xlsx")
    _MM_RE = re.compile(r'(?:^|[ +\-_])MM(?:[ +\-_.]|$)')

    def _company_match(key, name_up):
        if key == "MM":
            return bool(_MM_RE.search(name_up))
        return key in name_up

    def scan_states(src_path):
        states = []
        try:
            for item in sorted(Path(src_path).iterdir()):
                if item.is_dir() and not item.name.startswith(('.', '_')):
                    books = {}
                    for f in item.iterdir():
                        if f.is_file() and f.suffix.lower() in ('.xlsx', '.xlsm', '.xls'):
                            name_up = f.name.upper()
                            matched = next((k for k in DETECT_ORDER if _company_match(k, name_up)), None)
                            if matched:
                                books.setdefault(matched, []).append(f)
                    has_ngic  = "NGIC" in books and len(books["NGIC"]) == 1
                    conflicts = [k for k, v in books.items() if len(v) > 1]
                    states.append({"name": item.name, "path": item, "books": books,
                                   "ready": has_ngic and not conflicts,
                                   "conflicts": conflicts, "has_ngic": has_ngic})
        except Exception:
            pass
        return states

    # ── Mode toggle ────────────────────────────────────────────────────────────
    mode = st.session_state.mode
    tc1, tc2, tc3, _ = st.columns([2, 2, 2, 6])
    with tc1:
        if st.button("Individual State", key="btn_ind", use_container_width=True,
                     type="primary" if mode == "individual" else "secondary"):
            if mode != "individual":
                st.session_state.mode = "individual"
                st.session_state.confirm_step = "idle"
                st.rerun()
    with tc2:
        if st.button("Multiple States", key="btn_mul", use_container_width=True,
                     type="primary" if mode == "multiple" else "secondary"):
            if mode != "multiple":
                st.session_state.mode = "multiple"
                st.session_state.multi_step = "idle"
                st.rerun()
    with tc3:
        if st.button("Small & Middle Market", key="btn_sm", use_container_width=True,
                     type="primary" if mode == "small_market" else "secondary"):
            if mode != "small_market":
                st.session_state.mode = "small_market"
                st.session_state.sm_confirm_step = "idle"
                st.rerun()

    spacer(16)

    # ══════════════════════════════════════════════════════════════════════════
    # INDIVIDUAL STATE MODE
    # ══════════════════════════════════════════════════════════════════════════
    if mode == "individual":
        L, R = st.columns([13, 7], gap="large")

        with L:
            st.markdown('<div class="sec-label">&#128194; &nbsp;Proposed Ratebooks</div>', unsafe_allow_html=True)

            uploaded = st.file_uploader(
            "Select all ratebook files at once — filenames must contain the company code (NGIC, MM, NACO, …)",
            type=["xlsx", "xlsm", "xls"],
            accept_multiple_files=True,
            key=f"multi_up_{st.session_state.upload_reset}",
        )

            # ── Auto-detect & assign ───────────────────────────────────────
            if uploaded:
                grouped = {}
                for f in uploaded:
                    name_up = f.name.upper()
                    matched = next((k for k in DETECT_ORDER if _company_match(k, name_up)), None)
                    grouped.setdefault(matched or "NGIC", []).append(f)
                for key in ALL_KEYS:
                    files = grouped.get(key, [])
                    if len(files) == 1:
                        st.session_state[f"file_{key}"] = {"name": files[0].name, "bytes": files[0].read()}
                    elif len(files) > 1:
                        st.session_state[f"file_{key}"] = {"error": "multiple", "names": [f.name for f in files]}

            # ── Assignment table ───────────────────────────────────────────
            LABELS = {"NGIC": "Required", "CW": "Optional"}
            rows_html = ""; n_ok = n_err = 0
            for key in ALL_KEYS:
                val = st.session_state.get(f"file_{key}")
                bh = '<span class="ab-req">Required</span>' if LABELS.get(key) == "Required" else ('<span class="ab-opt">Optional</span>' if LABELS.get(key) == "Optional" else "")
                if val is None:
                    rows_html += f'<div class="arow arow-empty"><span class="aco">{key} {bh}</span><span class="afile">Not uploaded</span><span class="astat astat-empty">—</span></div>'
                elif "error" in val:
                    n_err += 1
                    rows_html += f'<div class="arow arow-error"><span class="aco">{key} {bh}</span><span class="afile afile-err">&#9888;&nbsp; Multiple files: {", ".join(val["names"])}</span><span class="astat astat-err">&#10005;</span></div>'
                else:
                    n_ok += 1
                    rows_html += f'<div class="arow arow-ok"><span class="aco">{key} {bh}</span><span class="afile afile-assigned">{val["name"]}</span><span class="astat astat-ok">&#10003;</span></div>'
            summary = f'{n_ok} assigned' + (f' &nbsp;&middot;&nbsp; <span style="color:#C8102E;font-weight:700;">{n_err} conflict{"s" if n_err>1 else ""}</span>' if n_err else '')
            st.markdown(f'<div class="assign-wrap"><div class="assign-hdr"><span>File Assignment</span><span>{summary}</span></div>{rows_html}</div>', unsafe_allow_html=True)

            if any(st.session_state[f"file_{k}"] for k in ALL_KEYS):
                spacer(8)
                _, clr = st.columns([5, 1])
                with clr:
                    if st.button("Clear all", type="secondary"):
                        for k in ALL_KEYS: st.session_state[f"file_{k}"] = None
                        st.session_state.upload_reset += 1
                        st.session_state.run_status = "idle"
                        st.rerun()

        with R:
            st.markdown('<div class="sec-label">&#9881; &nbsp;Configuration</div>', unsafe_allow_html=True)
            st.markdown('<p class="f-label">&#128193; &nbsp;Save Location</p>', unsafe_allow_html=True)
            typed = st.text_input("save_path", value=st.session_state.save_dir, placeholder="Paste path or click Browse", label_visibility="collapsed")
            if typed != st.session_state.save_dir: st.session_state.save_dir = typed
            if st.button("Browse", key="browse_btn"):
                folder = browse_folder()
                if folder: st.session_state.save_dir = folder; st.rerun()
            if st.session_state.save_dir:
                p = st.session_state.save_dir
                st.markdown(f'<p class="f-ok">&#10003; &nbsp;{("…"+p[-38:]) if len(p)>40 else p}</p>', unsafe_allow_html=True)
            else:
                st.markdown('<p class="f-hint">Browse your device or paste the full folder path</p>', unsafe_allow_html=True)

            spacer(6)
            st.markdown('<p class="f-label">&#128202; &nbsp;Schedule Rating Mod</p>', unsafe_allow_html=True)
            nc, pc = st.columns([3, 1])
            with nc:
                tm = st.number_input("mod_num", min_value=0, max_value=100, value=st.session_state.sched_mod, step=1, label_visibility="collapsed")
                if tm != st.session_state.sched_mod: st.session_state.sched_mod = int(tm)
            with pc:
                st.markdown(f'<div style="display:flex;align-items:center;height:42px;padding-left:4px;"><span style="font-size:22px;font-weight:700;color:#1A5DAB;line-height:1;">{st.session_state.sched_mod}<span style="font-size:13px;font-weight:400;color:#6B7A9E;">%</span></span></div>', unsafe_allow_html=True)
            spacer(6)
            sv = st.slider("mod_slider", 0, 100, value=st.session_state.sched_mod, step=1, format="%d%%", label_visibility="collapsed")
            if sv != st.session_state.sched_mod: st.session_state.sched_mod = sv; st.rerun()
            st.markdown('<p class="f-hint">Rule 417 &middot; State Schedule Rating Maximum Modification Threshold</p>', unsafe_allow_html=True)

            spacer(6)
            st.markdown('<div class="sec-label">&#128203; &nbsp;Readiness</div>', unsafe_allow_html=True)
            has_files = any_req(); save_ok = bool(st.session_state.save_dir)
            nr_now = n_req(); sdv = st.session_state.save_dir; mv = st.session_state.sched_mod
            req_sub  = f"All {len(REQUIRED)} ratebooks uploaded" if all_req() else f"{nr_now} of {len(REQUIRED)} ratebooks uploaded"
            save_sub = (("…"+sdv[-36:]) if len(sdv)>38 else sdv) if save_ok else "Not yet selected"

            def rdy(ok, title, sub):
                d = "dot-ok" if ok else "dot-wait"; i = "&#10003;" if ok else "&#9675;"
                return f'<div class="rdy-row"><div class="rdy-dot {d}">{i}</div><div><div class="rdy-title">{title}</div><div class="rdy-sub">{sub}</div></div></div>'

            ngic_uploaded = has_ngic(); ngic_sub = "Uploaded" if ngic_uploaded else "Required — please upload NGIC"
            st.markdown('<div class="rdy-card">'
                + rdy(ngic_uploaded, 'NGIC Ratebook <span style="font-size:10px;color:#C8102E;font-weight:600;">REQUIRED</span>', ngic_sub)
                + rdy(has_files, f'Other Ratebooks &nbsp;<span style="font-size:10px;color:#6B7A9E;font-weight:400;">{nr_now}/{len(REQUIRED)}</span>', req_sub)
                + rdy(save_ok, "Save location", save_sub)
                + rdy(True, f'Schedule Mod &nbsp;<span style="font-size:10px;color:#6B7A9E;font-weight:400;">{mv}%</span>', "Rule 417 threshold")
                + '</div>', unsafe_allow_html=True)

            ngic_ok = has_ngic(); ready = ngic_ok and save_ok

            if st.session_state.confirm_step == "idle":
                if ready:
                    st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                    if st.button("Create Rate Pages", key="run_btn", use_container_width=True):
                        st.session_state.confirm_step = "confirm"; st.session_state.run_status = "idle"; st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)
                else:
                    missing = (["NGIC ratebook"] if not ngic_ok else []) + (["save location"] if not save_ok else [])
                    st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                    st.button(f"Waiting \u2014 {', '.join(missing)}", key="run_btn_dis", use_container_width=True, disabled=True)
                    st.markdown('</div>', unsafe_allow_html=True)

            elif st.session_state.confirm_step == "confirm":
                st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                st.button("Create Rate Pages", key="run_btn_cfm", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                st.markdown('<div class="warn-box"><div class="wb-head"><span class="wb-icon">⚠️</span><span class="wb-title">Close &amp; save all open Excel files</span></div><p class="wb-body">The builder needs exclusive access to the workbooks. Please save and close any open <code>.xlsx</code> / <code>.xlsm</code> files before proceeding.</p></div>', unsafe_allow_html=True)
                spacer(8)
                bc1, bc2 = st.columns(2)
                with bc1:
                    if st.button("Cancel", key="cancel_btn", use_container_width=True, type="secondary"):
                        st.session_state.confirm_step = "idle"; st.rerun()
                with bc2:
                    if st.button("Proceed", key="proceed_btn", use_container_width=True, type="primary"):
                        st.session_state.confirm_step = "processing"; st.rerun()

            elif st.session_state.confirm_step == "processing":
                st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                st.button("Processing Excel...", key="run_btn_proc", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                loader_ph = st.empty()
                def update_progress(msg):
                    loader_ph.markdown(f'<div class="inline-loader"><div class="spin-ring"></div><div><div class="loader-label">Creating Excel rate pages…</div><div class="loader-sub">{msg}</div></div></div>', unsafe_allow_html=True)
                update_progress("Please wait while the workbooks are processed.")
                from BA.BARatePages import run as run_rate_pages
                try:
                    def _rb(k):
                        f = st.session_state.get(f"file_{k}")
                        return io.BytesIO(f["bytes"]) if f and "error" not in f else None
                    xlsx_out, pdf_out = run_rate_pages(
                        NGICRatebook=_rb("NGIC"), MMRatebook=_rb("MM"), NACORatebook=_rb("NACO"),
                        NAFFRatebook=_rb("NAFF"), NICOFRatebook=_rb("NICOF"), HICNJRatebook=_rb("HICNJ"),
                        CCMICRatebook=_rb("CCMIC"), NWAGRatebook=_rb("NWAG"), CWRatebook=_rb("CW"),
                        folder_selected=st.session_state.save_dir,
                        SchedRatingMod=int(st.session_state.sched_mod) or None,
                        progress_callback=update_progress, skip_pdf=True)
                    st.session_state.xlsx_path = xlsx_out; st.session_state.pdf_path = pdf_out
                    st.session_state.run_status = "success"; st.session_state.pdf_status = "idle"
                except Exception as e:
                    import traceback; traceback.print_exc()
                    st.session_state.run_status = "error"; st.session_state.run_msg = str(e)
                st.session_state.confirm_step = "idle"; st.rerun()

            elif st.session_state.confirm_step == "pdf_processing":
                st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                st.button("Generating PDF...", key="pdf_btn_proc", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                loader_ph2 = st.empty()
                def update_pdf_progress(msg):
                    loader_ph2.markdown(f'<div class="inline-loader"><div class="spin-ring"></div><div><div class="loader-label">Converting to PDF…</div><div class="loader-sub">{msg}</div></div></div>', unsafe_allow_html=True)
                from BA.BARatePages import generate_pdf_only
                try:
                    generate_pdf_only(st.session_state.xlsx_path, st.session_state.pdf_path, progress_callback=update_pdf_progress)
                    st.session_state.pdf_status = "success"
                except Exception as e:
                    import traceback; traceback.print_exc()
                    st.session_state.pdf_status = "error"; st.session_state.run_msg = str(e)
                st.session_state.confirm_step = "idle"; st.rerun()

            if st.session_state.run_status == "success":
                spacer(10)
                st.success(f"&#10003;  Excel created: {Path(st.session_state.xlsx_path).name}")
                if st.session_state.pdf_status != "success":
                    st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                    if st.button("Generate PDF Document", key="gen_pdf_btn", use_container_width=True):
                        st.session_state.confirm_step = "pdf_processing"; st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)
                    if st.session_state.pdf_status == "error":
                        st.error(f"PDF Error: {st.session_state.run_msg}")
                else:
                    st.success(f"&#10003;  PDF created: {Path(st.session_state.pdf_path).name}")
            elif st.session_state.run_status == "error":
                spacer(10); st.error(st.session_state.run_msg)

            spacer(24)
            st.markdown('<div style="padding-top:14px;border-top:1px solid var(--border);"><p style="font-size:10px;color:#8892A4;letter-spacing:0.8px;text-transform:uppercase;text-align:center;margin:0;line-height:1.9;">Nationwide Insurance &nbsp;&middot;&nbsp; BA Analytics Division<br>Internal Use Only</p></div>', unsafe_allow_html=True)

    # ══════════════════════════════════════════════════════════════════════════
    # MULTIPLE STATES MODE
    # ══════════════════════════════════════════════════════════════════════════
    elif mode == "multiple":
        L, R = st.columns([13, 7], gap="large")

        with L:
            st.markdown('<div class="sec-label">&#128194; &nbsp;Source Folder</div>', unsafe_allow_html=True)
            st.markdown('<p class="f-label">&#128193; &nbsp;Main Ratebooks Folder</p>', unsafe_allow_html=True)
            st.markdown('<p class="f-hint">Select the folder that contains one subfolder per state. Each subfolder must contain that state\'s ratebook files.</p>', unsafe_allow_html=True)
            spacer(4)
            typed_src = st.text_input("multi_src_path", value=st.session_state.multi_src_dir, placeholder="Paste path or click Browse", label_visibility="collapsed", key="multi_src_input")
            if typed_src != st.session_state.multi_src_dir:
                st.session_state.multi_src_dir = typed_src; st.session_state.multi_step = "idle"; st.session_state.multi_results = []; st.session_state.multi_sched_map = {}
            if st.button("Browse", key="browse_src_btn"):
                folder = browse_folder()
                if folder: st.session_state.multi_src_dir = folder; st.session_state.multi_step = "idle"; st.session_state.multi_results = []; st.session_state.multi_sched_map = {}; st.rerun()

            if st.session_state.multi_src_dir:
                src_path = Path(st.session_state.multi_src_dir)
                if src_path.exists() and src_path.is_dir():
                    p = str(src_path)
                    st.markdown(f'<p class="f-ok">&#10003; &nbsp;{("…"+p[-38:]) if len(p)>40 else p}</p>', unsafe_allow_html=True)
                    spacer(14)
                    states = scan_states(src_path)
                    if not states:
                        st.markdown('<p class="f-hint">No state subfolders found in this directory.</p>', unsafe_allow_html=True)
                    else:
                        n_ready  = sum(1 for s in states if s["ready"])
                        n_issues = len(states) - n_ready
                        issue_txt = f' &nbsp;&middot;&nbsp; <span style="color:#C8102E;font-weight:700;">{n_issues} issue{"s" if n_issues>1 else ""}</span>' if n_issues else ''
                        state_rows = ""
                        for s in states:
                            found_str = ", ".join(sorted(s["books"].keys())) or "—"
                            if s["ready"]:
                                state_rows += f'<div class="arow arow-ok" style="grid-template-columns:110px 1fr 28px;"><span class="aco">{s["name"]}</span><span class="afile afile-assigned">{found_str}</span><span class="astat astat-ok">&#10003;</span></div>'
                            elif s["conflicts"]:
                                state_rows += f'<div class="arow arow-error" style="grid-template-columns:110px 1fr 28px;"><span class="aco">{s["name"]}</span><span class="afile afile-err">&#9888;&nbsp; Conflicts: {", ".join(s["conflicts"])}</span><span class="astat astat-err">&#9888;</span></div>'
                            elif not s["has_ngic"]:
                                state_rows += f'<div class="arow arow-error" style="grid-template-columns:110px 1fr 28px;"><span class="aco">{s["name"]}</span><span class="afile afile-err">Missing NGIC &nbsp;({found_str})</span><span class="astat astat-err">&#10005;</span></div>'
                            else:
                                state_rows += f'<div class="arow arow-empty" style="grid-template-columns:110px 1fr 28px;"><span class="aco">{s["name"]}</span><span class="afile">{found_str}</span><span class="astat astat-empty">—</span></div>'
                        st.markdown(f'<div class="assign-wrap"><div class="assign-hdr"><span>States Detected &nbsp;({len(states)})</span><span>{n_ready} ready{issue_txt}</span></div>{state_rows}</div>', unsafe_allow_html=True)
                else:
                    st.markdown('<p style="font-size:11px;color:#C8102E;margin:4px 0;">Path not found or not a directory.</p>', unsafe_allow_html=True)

        with R:
            st.markdown('<div class="sec-label">&#9881; &nbsp;Configuration</div>', unsafe_allow_html=True)
            st.markdown('<p class="f-label">&#128193; &nbsp;Save Location</p>', unsafe_allow_html=True)
            st.markdown('<p class="f-hint">Each state\'s Excel will be saved in <code>Save Location / State /</code></p>', unsafe_allow_html=True)
            spacer(4)
            typed_save = st.text_input("multi_save_path", value=st.session_state.multi_save_dir, placeholder="Paste path or click Browse", label_visibility="collapsed", key="multi_save_input")
            if typed_save != st.session_state.multi_save_dir: st.session_state.multi_save_dir = typed_save
            if st.button("Browse", key="browse_save_btn"):
                folder = browse_folder()
                if folder: st.session_state.multi_save_dir = folder; st.rerun()
            if st.session_state.multi_save_dir:
                p = st.session_state.multi_save_dir
                st.markdown(f'<p class="f-ok">&#10003; &nbsp;{("…"+p[-38:]) if len(p)>40 else p}</p>', unsafe_allow_html=True)
            else:
                st.markdown('<p class="f-hint">Choose where all output files will be saved.</p>', unsafe_allow_html=True)

            spacer(6)
            st.markdown('<p class="f-label">&#128202; &nbsp;Schedule Rating Mod &mdash; Per State</p>', unsafe_allow_html=True)
            st.markdown('<p class="f-hint">Rule 417 &middot; Each state can have its own threshold</p>', unsafe_allow_html=True)
            spacer(4)

            # ── Mode toggle ─────────────────────────────────────────────────
            _sched_opts = ["Upload Excel", "Enter Manually"]
            _sched_idx  = 0 if st.session_state.multi_sched_mode == "upload" else 1
            _sched_pick = st.radio(
                "sched_mode_pick",
                options=_sched_opts,
                index=_sched_idx,
                horizontal=True,
                label_visibility="collapsed",
                key="multi_sched_mode_radio",
            )
            _new_mode = "upload" if _sched_pick == "Upload Excel" else "manual"
            if _new_mode != st.session_state.multi_sched_mode:
                st.session_state.multi_sched_mode = _new_mode
                st.rerun()

            # ── Detect states early for this section ────────────────────────
            _src_ok_sched = bool(st.session_state.multi_src_dir) and Path(st.session_state.multi_src_dir).is_dir()
            _states_sched = scan_states(st.session_state.multi_src_dir) if _src_ok_sched else []

            # ── Upload Excel branch ─────────────────────────────────────────
            if st.session_state.multi_sched_mode == "upload":
                spacer(4)
                st.markdown(
                    '<p class="f-hint"><b>Col A</b> = State name &nbsp;&middot;&nbsp; '
                    '<b>Col B</b> = Schedule Rating % &nbsp;(no header row required).<br>'
                    'Only rows whose state name matches a detected folder are applied.</p>',
                    unsafe_allow_html=True,
                )
                _sched_file = st.file_uploader(
                    "Upload schedule rating Excel",
                    type=["xlsx", "xls"],
                    key="multi_sched_excel_uploader",
                    label_visibility="collapsed",
                )
                if _sched_file is not None:
                    import pandas as _pd
                    try:
                        _df = _pd.read_excel(io.BytesIO(_sched_file.read()), header=None)
                        _new_excel = {}
                        for _, _row in _df.iterrows():
                            try:
                                _sn = str(_row.iloc[0]).strip()
                                _sv = int(float(str(_row.iloc[1]).strip()))
                                if _sn and _sn.lower() not in ("nan", "none", ""):
                                    _new_excel[_sn] = max(0, min(100, _sv))
                            except Exception:
                                pass
                        if _new_excel != st.session_state.multi_sched_excel:
                            st.session_state.multi_sched_excel = _new_excel
                            # Pre-populate sched_map for matched detected states
                            for _s in _states_sched:
                                _nm = _s["name"]
                                if _nm in _new_excel:
                                    st.session_state.multi_sched_map[_nm] = _new_excel[_nm]
                            st.rerun()
                    except Exception as _exc:
                        st.markdown(f'<p style="font-size:11px;color:#C8102E;margin:4px 0;">&#9888; Could not parse file: {_exc}</p>', unsafe_allow_html=True)

            # ── Per-state input grid ─────────────────────────────────────────
            if _states_sched:
                spacer(6)
                _n_set = sum(
                    1 for _s in _states_sched
                    if st.session_state.multi_sched_map.get(_s["name"], 0) > 0
                )
                # Apply any excel defaults not yet in sched_map
                if st.session_state.multi_sched_excel and st.session_state.multi_sched_mode == "upload":
                    for _s in _states_sched:
                        _nm = _s["name"]
                        if _nm not in st.session_state.multi_sched_map and _nm in st.session_state.multi_sched_excel:
                            st.session_state.multi_sched_map[_nm] = st.session_state.multi_sched_excel[_nm]

                st.markdown(
                    f'<div class="assign-hdr" style="border:1px solid var(--border);border-radius:8px 8px 0 0;'
                    f'padding:9px 14px;margin-bottom:0;">'
                    f'<span>Per-State Schedule Rating</span>'
                    f'<span style="color:{"var(--ok-fg)" if _n_set==len(_states_sched) else "var(--muted)"};">'
                    f'{_n_set}&thinsp;/&thinsp;{len(_states_sched)} configured</span></div>',
                    unsafe_allow_html=True,
                )
                st.markdown('<div style="border:1px solid var(--border);border-top:none;border-radius:0 0 8px 8px;overflow:hidden;">', unsafe_allow_html=True)
                for _i, _s in enumerate(_states_sched):
                    _nm  = _s["name"]
                    _exc = st.session_state.multi_sched_excel.get(_nm)
                    _cur = int(st.session_state.multi_sched_map.get(_nm, _exc if _exc is not None else 0))

                    _bg   = "#F9FBF9" if _i % 2 == 0 else "#FFFFFF"
                    _src_badge = ""
                    if _exc is not None and st.session_state.multi_sched_mode == "upload":
                        _src_badge = ' &nbsp;<span style="font-size:8px;font-weight:700;color:var(--ok-fg);letter-spacing:0.5px;text-transform:uppercase;">excel</span>'

                    _lc, _ic, _pc = st.columns([5, 3, 1])
                    with _lc:
                        st.markdown(
                            f'<div style="display:flex;align-items:center;height:38px;padding:0 8px;'
                            f'font-size:12px;font-weight:600;color:var(--text);background:{_bg};">'
                            f'{_nm}{_src_badge}</div>',
                            unsafe_allow_html=True,
                        )
                    with _ic:
                        _nv = st.number_input(
                            f"sr_{_nm}",
                            min_value=0, max_value=100,
                            value=_cur,
                            step=1,
                            key=f"msm_{_nm}",
                            label_visibility="collapsed",
                        )
                        if int(_nv) != st.session_state.multi_sched_map.get(_nm):
                            st.session_state.multi_sched_map[_nm] = int(_nv)
                    with _pc:
                        st.markdown(
                            f'<div style="display:flex;align-items:center;height:38px;font-size:12px;'
                            f'color:var(--muted);">%</div>',
                            unsafe_allow_html=True,
                        )
                st.markdown('</div>', unsafe_allow_html=True)
            elif not _src_ok_sched:
                st.markdown('<p class="f-hint">Select a source folder above to configure per-state values.</p>', unsafe_allow_html=True)
            else:
                st.markdown('<p class="f-hint">No state folders detected yet.</p>', unsafe_allow_html=True)

            spacer(6)
            gen_pdf = st.checkbox("Generate PDF for each state", value=st.session_state.multi_gen_pdf, key="multi_pdf_chk")
            if gen_pdf != st.session_state.multi_gen_pdf: st.session_state.multi_gen_pdf = gen_pdf
            if gen_pdf:
                st.markdown('<p class="f-hint">PDFs saved to <code>Save Location / PDF /</code></p>', unsafe_allow_html=True)

            spacer(6)
            st.markdown('<div class="sec-label">&#128203; &nbsp;Readiness</div>', unsafe_allow_html=True)
            src_ok      = bool(st.session_state.multi_src_dir) and Path(st.session_state.multi_src_dir).is_dir()
            save_ok_m   = bool(st.session_state.multi_save_dir)
            states_list = scan_states(st.session_state.multi_src_dir) if src_ok else []
            n_ready_m   = sum(1 for s in states_list if s["ready"])
            ready_m     = src_ok and save_ok_m and n_ready_m > 0

            def rdy(ok, title, sub):
                d = "dot-ok" if ok else "dot-wait"; i = "&#10003;" if ok else "&#9675;"
                return f'<div class="rdy-row"><div class="rdy-dot {d}">{i}</div><div><div class="rdy-title">{title}</div><div class="rdy-sub">{sub}</div></div></div>'

            src_sub  = (f"{len(states_list)} folders, {n_ready_m} ready" if states_list else "No states found") if src_ok else "Not selected"
            save_sub = (("…"+st.session_state.multi_save_dir[-36:]) if len(st.session_state.multi_save_dir)>38 else st.session_state.multi_save_dir) if save_ok_m else "Not yet selected"
            st.markdown('<div class="rdy-card">'
                + rdy(src_ok and bool(states_list), "Source Folder", src_sub)
                + rdy(n_ready_m > 0, f'States Ready &nbsp;<span style="font-size:10px;color:#6B7A9E;">{n_ready_m}/{len(states_list)}</span>', f"{n_ready_m} state{'s' if n_ready_m!=1 else ''} with valid NGIC ratebook")
                + rdy(save_ok_m, "Save Location", save_sub)
                + rdy(True, f'Schedule Mod &nbsp;<span style="font-size:10px;color:#6B7A9E;">Per State</span>', f'{sum(1 for s in states_list if st.session_state.multi_sched_map.get(s["name"],0)>0)} of {len(states_list)} states configured' if states_list else "No states detected")
                + '</div>', unsafe_allow_html=True)

            if st.session_state.multi_step == "idle":
                if ready_m:
                    st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                    if st.button(f"Create Rate Pages for {n_ready_m} State{'s' if n_ready_m!=1 else ''}", key="multi_run_btn", use_container_width=True):
                        st.session_state.multi_step = "confirm"; st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)
                else:
                    missing_m = (["source folder"] if not src_ok else (["no ready states"] if not n_ready_m else [])) + (["save location"] if not save_ok_m else [])
                    st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                    st.button(f"Waiting \u2014 {', '.join(missing_m)}", key="multi_run_dis", use_container_width=True, disabled=True)
                    st.markdown('</div>', unsafe_allow_html=True)

            elif st.session_state.multi_step == "confirm":
                st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                st.button(f"Create Rate Pages for {n_ready_m} State{'s' if n_ready_m!=1 else ''}", key="multi_run_cfm", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                st.markdown('<div class="warn-box"><div class="wb-head"><span class="wb-icon">⚠️</span><span class="wb-title">Close &amp; save all open Excel files</span></div><p class="wb-body">The builder needs exclusive access to all workbooks. Please save and close any open <code>.xlsx</code> / <code>.xlsm</code> files before proceeding.</p></div>', unsafe_allow_html=True)
                spacer(8)
                mc1, mc2 = st.columns(2)
                with mc1:
                    if st.button("Cancel", key="multi_cancel_btn", use_container_width=True, type="secondary"):
                        st.session_state.multi_step = "idle"; st.rerun()
                with mc2:
                    if st.button("Proceed", key="multi_proceed_btn", use_container_width=True, type="primary"):
                        st.session_state.multi_step = "processing"; st.rerun()

            elif st.session_state.multi_step == "processing":
                st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                st.button("Processing states...", key="multi_proc_btn", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)

                from BA.BARatePages import run as run_rate_pages, generate_pdf_only
                src_path_m   = Path(st.session_state.multi_src_dir)
                save_path_m  = Path(st.session_state.multi_save_dir)
                states_to_run = [s for s in scan_states(src_path_m) if s["ready"]]
                pdf_dir = save_path_m / "PDF"
                if st.session_state.multi_gen_pdf: pdf_dir.mkdir(parents=True, exist_ok=True)

                prog_bar    = st.progress(0.0)
                state_ph    = st.empty()
                results = []

                for idx, s in enumerate(states_to_run):
                    sname = s["name"]
                    state_ph.markdown(f'<div class="multi-progress-card"><div class="mp-label">Processing</div><div class="mp-state">{sname}</div><div class="mp-count">{idx+1} of {len(states_to_run)}</div></div>', unsafe_allow_html=True)
                    out_dir = save_path_m / sname
                    out_dir.mkdir(parents=True, exist_ok=True)
                    def _p(k): files = s["books"].get(k); return files[0] if files and len(files)==1 else None
                    try:
                        xlsx_out, _ = run_rate_pages(
                            NGICRatebook=_p("NGIC"), MMRatebook=_p("MM"), NACORatebook=_p("NACO"),
                            NAFFRatebook=_p("NAFF"), NICOFRatebook=_p("NICOF"), HICNJRatebook=_p("HICNJ"),
                            CCMICRatebook=_p("CCMIC"), NWAGRatebook=_p("NWAG"), CWRatebook=None,
                            folder_selected=str(out_dir), SchedRatingMod=int(st.session_state.multi_sched_map.get(sname, 0)) or None, skip_pdf=True)
                        pdf_out = None
                        if st.session_state.multi_gen_pdf:
                            pdf_file = pdf_dir / (Path(xlsx_out).stem + ".pdf")
                            generate_pdf_only(xlsx_out, str(pdf_file))
                            pdf_out = str(pdf_file)
                        results.append({"state": sname, "xlsx": xlsx_out, "pdf": pdf_out, "error": None})
                    except Exception as e:
                        import traceback; traceback.print_exc()
                        results.append({"state": sname, "xlsx": None, "pdf": None, "error": str(e)})
                    prog_bar.progress((idx + 1) / len(states_to_run))

                state_ph.empty()
                st.session_state.multi_results = results
                st.session_state.multi_step = "done"
                st.rerun()

            elif st.session_state.multi_step == "done":
                results   = st.session_state.multi_results
                n_success = sum(1 for r in results if not r["error"])
                n_failed  = len(results) - n_success
                if n_failed == 0:
                    st.success(f"&#10003;  All {n_success} state{'s' if n_success!=1 else ''} completed successfully")
                else:
                    st.warning(f"{n_success} completed &nbsp;&middot;&nbsp; {n_failed} failed")
                result_rows = ""
                for r in results:
                    if r["error"]:
                        result_rows += f'<div class="arow arow-error"><span class="aco">{r["state"]}</span><span class="afile afile-err">{str(r["error"])[:70]}</span><span class="astat astat-err">&#10005;</span></div>'
                    else:
                        pdf_tag = ' &nbsp;<span style="color:var(--ok-fg);font-size:10px;">+ PDF</span>' if r["pdf"] else ''
                        result_rows += f'<div class="arow arow-ok"><span class="aco">{r["state"]}</span><span class="afile afile-assigned">{Path(r["xlsx"]).name}{pdf_tag}</span><span class="astat astat-ok">&#10003;</span></div>'
                st.markdown(f'<div class="assign-wrap"><div class="assign-hdr"><span>Results</span><span>{n_success}/{len(results)} completed</span></div>{result_rows}</div>', unsafe_allow_html=True)
                spacer(8)
                if st.button("Start Over", key="multi_reset_btn", type="secondary"):
                    st.session_state.multi_step = "idle"; st.session_state.multi_results = []; st.rerun()

            spacer(24)
            st.markdown('<div style="padding-top:14px;border-top:1px solid var(--border);"><p style="font-size:10px;color:#8892A4;letter-spacing:0.8px;text-transform:uppercase;text-align:center;margin:0;line-height:1.9;">Nationwide Insurance &nbsp;&middot;&nbsp; BA Analytics Division<br>Internal Use Only</p></div>', unsafe_allow_html=True)

    # ══════════════════════════════════════════════════════════════════════════
    # SMALL & MIDDLE MARKET MODE
    # ══════════════════════════════════════════════════════════════════════════
    elif mode == "small_market":
        L, R = st.columns([13, 7], gap="large")

        with L:
            st.markdown('<div class="sec-label">&#128194; &nbsp;Small &amp; Middle Market Ratebooks</div>', unsafe_allow_html=True)
            st.markdown('<p class="f-hint">Upload the <b>Small Market</b> and/or <b>Middle Market</b> ratebook, plus the <b>Applies to All</b> ratebook (always required). Uploading SM builds Small Market rate pages; uploading MM builds Middle Market rate pages; uploading both builds both, as two separate files. Individual company ratebooks are created from each ratebook\'s own Company Deviation sheet — Applies to All is the state-level fallback for both (Middle Market here nests MM &rarr; Applies to All &rarr; CW, not the MM &rarr; NGIC &rarr; CW hierarchy used on the Individual State tab).</p>', unsafe_allow_html=True)
            spacer(4)

            uploaded_sm = st.file_uploader(
                "Select the Small Market ratebook file",
                type=["xlsx", "xlsm", "xls"],
                accept_multiple_files=False,
                key=f"sm_upload_{st.session_state.sm_upload_reset}",
            )
            if uploaded_sm:
                st.session_state["file_SM"] = {"name": uploaded_sm.name, "bytes": uploaded_sm.read()}

            spacer(4)
            uploaded_mm = st.file_uploader(
                "Select the Middle Market ratebook file",
                type=["xlsx", "xlsm", "xls"],
                accept_multiple_files=False,
                key=f"mm_upload_{st.session_state.sm_upload_reset}",
            )
            if uploaded_mm:
                st.session_state["file_MM"] = {"name": uploaded_mm.name, "bytes": uploaded_mm.read()}

            spacer(4)
            uploaded_ata = st.file_uploader(
                "Select the Applies to All ratebook file",
                type=["xlsx", "xlsm", "xls"],
                accept_multiple_files=False,
                key=f"ata_upload_{st.session_state.sm_upload_reset}",
            )
            if uploaded_ata:
                st.session_state["file_ATA"] = {"name": uploaded_ata.name, "bytes": uploaded_ata.read()}

            sm_val  = st.session_state.get("file_SM")
            mm_val  = st.session_state.get("file_MM")
            ata_val = st.session_state.get("file_ATA")
            n_ok_sm = sum(1 for v in [sm_val, mm_val, ata_val] if v and "error" not in v)

            def _sm_row(label, val, required=True):
                badge = '<span class="ab-req">Required</span>' if required else ''
                if val and "error" not in val:
                    return f'<div class="arow arow-ok"><span class="aco">{label} {badge}</span><span class="afile afile-assigned">{val["name"]}</span><span class="astat astat-ok">&#10003;</span></div>'
                return f'<div class="arow arow-empty"><span class="aco">{label} {badge}</span><span class="afile">Not uploaded</span><span class="astat astat-empty">—</span></div>'

            st.markdown(f'<div class="assign-wrap"><div class="assign-hdr"><span>File Assignment</span><span>{n_ok_sm} assigned</span></div>'
                + _sm_row("SM", sm_val, required=False) + _sm_row("MM", mm_val, required=False) + _sm_row("Applies to All", ata_val)
                + '</div>', unsafe_allow_html=True)

            if sm_val or mm_val or ata_val:
                spacer(8)
                _, clr = st.columns([5, 1])
                with clr:
                    if st.button("Clear all", type="secondary", key="sm_clear"):
                        st.session_state["file_SM"] = None
                        st.session_state["file_MM"] = None
                        st.session_state["file_ATA"] = None
                        st.session_state.sm_upload_reset += 1
                        st.session_state.sm_run_status = "idle"
                        st.session_state.sm_pdf_status = "idle"
                        st.session_state.sm_build_results = []
                        st.rerun()

        with R:
            st.markdown('<div class="sec-label">&#9881; &nbsp;Configuration</div>', unsafe_allow_html=True)
            st.markdown('<p class="f-label">&#128193; &nbsp;Save Location</p>', unsafe_allow_html=True)
            typed_sm = st.text_input("sm_save_path", value=st.session_state.sm_save_dir, placeholder="Paste path or click Browse", label_visibility="collapsed")
            if typed_sm != st.session_state.sm_save_dir: st.session_state.sm_save_dir = typed_sm
            if st.button("Browse", key="sm_browse_btn"):
                folder = browse_folder()
                if folder: st.session_state.sm_save_dir = folder; st.rerun()
            if st.session_state.sm_save_dir:
                p = st.session_state.sm_save_dir
                st.markdown(f'<p class="f-ok">&#10003; &nbsp;{("…"+p[-38:]) if len(p)>40 else p}</p>', unsafe_allow_html=True)
            else:
                st.markdown('<p class="f-hint">Browse your device or paste the full folder path</p>', unsafe_allow_html=True)

            spacer(6)
            st.markdown('<p class="f-label">&#128202; &nbsp;Schedule Rating Mod</p>', unsafe_allow_html=True)
            nc, pc = st.columns([3, 1])
            with nc:
                sm_tm = st.number_input("sm_mod_num", min_value=0, max_value=100, value=st.session_state.sm_sched_mod, step=1, label_visibility="collapsed")
                if sm_tm != st.session_state.sm_sched_mod: st.session_state.sm_sched_mod = int(sm_tm)
            with pc:
                st.markdown(f'<div style="display:flex;align-items:center;height:42px;padding-left:4px;"><span style="font-size:22px;font-weight:700;color:#1A5DAB;line-height:1;">{st.session_state.sm_sched_mod}<span style="font-size:13px;font-weight:400;color:#6B7A9E;">%</span></span></div>', unsafe_allow_html=True)
            spacer(6)
            sm_sv = st.slider("sm_mod_slider", 0, 100, value=st.session_state.sm_sched_mod, step=1, format="%d%%", label_visibility="collapsed")
            if sm_sv != st.session_state.sm_sched_mod: st.session_state.sm_sched_mod = sm_sv; st.rerun()
            st.markdown('<p class="f-hint">Rule 417 &middot; State Schedule Rating Maximum Modification Threshold</p>', unsafe_allow_html=True)

            spacer(6)
            st.markdown('<div class="sec-label">&#128203; &nbsp;Readiness</div>', unsafe_allow_html=True)
            sm_file_ok  = st.session_state.get("file_SM") is not None
            mm_file_ok  = st.session_state.get("file_MM") is not None
            ata_file_ok = st.session_state.get("file_ATA") is not None
            sm_save_ok  = bool(st.session_state.sm_save_dir)
            markets_ok  = sm_file_ok or mm_file_ok
            sm_ready    = markets_ok and ata_file_ok and sm_save_ok

            def rdy(ok, title, sub):
                d = "dot-ok" if ok else "dot-wait"; i = "&#10003;" if ok else "&#9675;"
                return f'<div class="rdy-row"><div class="rdy-dot {d}">{i}</div><div><div class="rdy-title">{title}</div><div class="rdy-sub">{sub}</div></div></div>'

            markets_sub = ", ".join(m for m, ok in (("SM", sm_file_ok), ("MM", mm_file_ok)) if ok) or "Upload the SM and/or MM ratebook"
            sm_sdv = st.session_state.sm_save_dir
            st.markdown('<div class="rdy-card">'
                + rdy(markets_ok, 'Market Ratebook(s) <span style="font-size:10px;color:#C8102E;font-weight:600;">REQUIRED — SM and/or MM</span>', markets_sub)
                + rdy(ata_file_ok, 'Applies to All <span style="font-size:10px;color:#C8102E;font-weight:600;">REQUIRED</span>', "Uploaded" if ata_file_ok else "Required — please upload Applies to All ratebook")
                + rdy(sm_save_ok, "Save location", (("…"+sm_sdv[-36:]) if len(sm_sdv)>38 else sm_sdv) if sm_save_ok else "Not yet selected")
                + rdy(True, f'Schedule Mod &nbsp;<span style="font-size:10px;color:#6B7A9E;font-weight:400;">{st.session_state.sm_sched_mod}%</span>', "Rule 417 threshold")
                + '</div>', unsafe_allow_html=True)

            if st.session_state.sm_confirm_step == "idle":
                if sm_ready:
                    st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                    if st.button("Create Rate Pages", key="sm_run_btn", use_container_width=True):
                        st.session_state.sm_confirm_step = "confirm"; st.session_state.sm_run_status = "idle"; st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)
                else:
                    missing = (["SM and/or MM ratebook"] if not markets_ok else []) + (["Applies to All ratebook"] if not ata_file_ok else []) + (["save location"] if not sm_save_ok else [])
                    st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                    st.button(f"Waiting — {', '.join(missing)}", key="sm_run_dis", use_container_width=True, disabled=True)
                    st.markdown('</div>', unsafe_allow_html=True)

            elif st.session_state.sm_confirm_step == "confirm":
                st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                st.button("Create Rate Pages", key="sm_run_cfm", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                st.markdown('<div class="warn-box"><div class="wb-head"><span class="wb-icon">⚠️</span><span class="wb-title">Close &amp; save all open Excel files</span></div><p class="wb-body">The builder needs exclusive access to the workbooks. Please save and close any open <code>.xlsx</code> / <code>.xlsm</code> files before proceeding.</p></div>', unsafe_allow_html=True)
                spacer(8)
                bc1, bc2 = st.columns(2)
                with bc1:
                    if st.button("Cancel", key="sm_cancel_btn", use_container_width=True, type="secondary"):
                        st.session_state.sm_confirm_step = "idle"; st.rerun()
                with bc2:
                    if st.button("Proceed", key="sm_proceed_btn", use_container_width=True, type="primary"):
                        st.session_state.sm_confirm_step = "processing"; st.rerun()

            elif st.session_state.sm_confirm_step == "processing":
                st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                st.button("Processing Excel...", key="sm_run_proc", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                loader_ph = st.empty()
                def update_progress(msg):
                    loader_ph.markdown(f'<div class="inline-loader"><div class="spin-ring"></div><div><div class="loader-label">Creating Excel rate pages…</div><div class="loader-sub">{msg}</div></div></div>', unsafe_allow_html=True)
                update_progress("Please wait while the workbooks are processed.")
                from BA.BARatePages import run as run_rate_pages
                try:
                    # Applies to All is shared across both markets' calls — read
                    # its raw bytes once, then wrap in a FRESH BytesIO per call
                    # (a stream is exhausted after being read once).
                    a = st.session_state.get("file_ATA")
                    ata_raw = a["bytes"] if a and "error" not in a else None

                    markets_to_build = []
                    if st.session_state.get("file_SM"):
                        markets_to_build.append("SM")
                    if st.session_state.get("file_MM"):
                        markets_to_build.append("MM")

                    results = []
                    for i, market in enumerate(markets_to_build, start=1):
                        def _cb(msg, _i=i, _n=len(markets_to_build), _m=market):
                            update_progress(f"[{_m} {_i}/{_n}] {msg}" if _n > 1 else msg)
                        f = st.session_state.get("file_SM") if market == "SM" else st.session_state.get("file_MM")
                        market_bytes = io.BytesIO(f["bytes"]) if f and "error" not in f else None
                        ata_bytes = io.BytesIO(ata_raw) if ata_raw is not None else None
                        xlsx_out, pdf_target = run_rate_pages(
                            NGICRatebook=None, MMRatebook=(market_bytes if market == "MM" else None),
                            NACORatebook=None, NAFFRatebook=None, NICOFRatebook=None, HICNJRatebook=None,
                            CCMICRatebook=None, NWAGRatebook=None, CWRatebook=None,
                            SMRatebook=(market_bytes if market == "SM" else None), ATARatebook=ata_bytes,
                            folder_selected=st.session_state.sm_save_dir,
                            SchedRatingMod=int(st.session_state.sm_sched_mod) or None,
                            progress_callback=_cb, skip_pdf=True)
                        results.append({"market": market, "xlsx": xlsx_out, "pdf_target": pdf_target,
                                         "pdf": None, "pdf_status": "idle"})

                    st.session_state.sm_build_results = results
                    st.session_state.sm_run_status = "success"; st.session_state.sm_pdf_status = "idle"
                except Exception as e:
                    import traceback; traceback.print_exc()
                    st.session_state.sm_run_status = "error"; st.session_state.sm_run_msg = str(e)
                st.session_state.sm_confirm_step = "idle"; st.rerun()

            elif st.session_state.sm_confirm_step == "pdf_processing":
                st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                st.button("Generating PDF...", key="sm_pdf_proc", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                loader_ph2 = st.empty()
                def update_pdf_progress(msg):
                    loader_ph2.markdown(f'<div class="inline-loader"><div class="spin-ring"></div><div><div class="loader-label">Converting to PDF…</div><div class="loader-sub">{msg}</div></div></div>', unsafe_allow_html=True)
                from BA.BARatePages import generate_pdf_only
                try:
                    results = st.session_state.sm_build_results
                    n = len(results)
                    for i, r in enumerate(results, start=1):
                        if r["pdf_status"] == "success":
                            continue
                        def _cb(msg, _i=i, _n=n, _m=r["market"]):
                            update_pdf_progress(f"[{_m} {_i}/{_n}] {msg}" if _n > 1 else msg)
                        generate_pdf_only(r["xlsx"], r["pdf_target"], progress_callback=_cb)
                        r["pdf"] = r["pdf_target"]; r["pdf_status"] = "success"
                    st.session_state.sm_pdf_status = "success"
                except Exception as e:
                    import traceback; traceback.print_exc()
                    st.session_state.sm_pdf_status = "error"; st.session_state.sm_run_msg = str(e)
                st.session_state.sm_confirm_step = "idle"; st.rerun()

            if st.session_state.sm_run_status == "success":
                spacer(10)
                results = st.session_state.sm_build_results
                for r in results:
                    st.success(f"&#10003;  {r['market']} Excel created: {Path(r['xlsx']).name}")
                if st.session_state.sm_pdf_status != "success":
                    st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                    pdf_label = "Generate PDF Documents" if len(results) > 1 else "Generate PDF Document"
                    if st.button(pdf_label, key="sm_gen_pdf_btn", use_container_width=True):
                        st.session_state.sm_confirm_step = "pdf_processing"; st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)
                    if st.session_state.sm_pdf_status == "error":
                        st.error(f"PDF Error: {st.session_state.sm_run_msg}")
                else:
                    for r in results:
                        st.success(f"&#10003;  {r['market']} PDF created: {Path(r['pdf']).name}")
            elif st.session_state.sm_run_status == "error":
                spacer(10); st.error(st.session_state.sm_run_msg)

            spacer(24)
            st.markdown('<div style="padding-top:14px;border-top:1px solid var(--border);"><p style="font-size:10px;color:#8892A4;letter-spacing:0.8px;text-transform:uppercase;text-align:center;margin:0;line-height:1.9;">Nationwide Insurance &nbsp;&middot;&nbsp; BA Analytics Division<br>Internal Use Only</p></div>', unsafe_allow_html=True)


# ─── FARM AUTO ───────────────────────────────────────────────────────────────
elif active_lob == "Farm Auto":

    DETECT_ORDER = ["HICNJ", "CCMIC", "NICOF", "NWAG", "NACO", "NAFF", "MM", "CW"]

    def scan_states(src_path):
        states = []
        try:
            for item in sorted(Path(src_path).iterdir()):
                if item.is_dir() and not item.name.startswith(('.', '_')):
                    books = {}
                    for f in item.iterdir():
                        if f.is_file() and f.suffix.lower() in ('.xlsx', '.xlsm', '.xls'):
                            name_up = f.name.upper()
                            matched = next((k for k in DETECT_ORDER if k in name_up), None)
                            if matched:
                                books.setdefault(matched, []).append(f)
                    has_nwag  = "NWAG" in books and len(books["NWAG"]) == 1
                    conflicts = [k for k, v in books.items() if len(v) > 1]
                    states.append({"name": item.name, "path": item, "books": books,
                                   "ready": has_nwag and not conflicts,
                                   "conflicts": conflicts, "has_nwag": has_nwag})
        except Exception:
            pass
        return states

    # ── Mode toggle ────────────────────────────────────────────────────────────
    mode = st.session_state.fa_mode
    tc1, tc2, _ = st.columns([2, 2, 8])
    with tc1:
        if st.button("Individual State", key="fa_btn_ind", use_container_width=True,
                     type="primary" if mode == "individual" else "secondary"):
            if mode != "individual":
                st.session_state.fa_mode = "individual"
                st.session_state.fa_confirm_step = "idle"
                st.rerun()
    with tc2:
        if st.button("Multiple States", key="fa_btn_mul", use_container_width=True,
                     type="primary" if mode == "multiple" else "secondary"):
            if mode != "multiple":
                st.session_state.fa_mode = "multiple"
                st.session_state.fa_multi_step = "idle"
                st.rerun()

    spacer(16)

    # ══════════════════════════════════════════════════════════════════════════
    # INDIVIDUAL STATE MODE
    # ══════════════════════════════════════════════════════════════════════════
    if mode == "individual":
        L, R = st.columns([13, 7], gap="large")

        with L:
            st.markdown('<div class="sec-label">&#128194; &nbsp;Proposed Ratebooks</div>', unsafe_allow_html=True)

            uploaded = st.file_uploader(
            "Select all ratebook files at once — filenames must contain the company code (NWAG, MM, NACO, …)",
            type=["xlsx", "xlsm", "xls"],
            accept_multiple_files=True,
            key=f"fa_multi_up_{st.session_state.fa_upload_reset}",
        )

            # ── Auto-detect & assign ───────────────────────────────────────
            if uploaded:
                grouped = {}
                for f in uploaded:
                    name_up = f.name.upper()
                    matched = next((k for k in DETECT_ORDER if k in name_up), None)
                    # FA default: files with no recognisable company code → NWAG
                    grouped.setdefault(matched or "NWAG", []).append(f)
                for key in ALL_KEYS:
                    files = grouped.get(key, [])
                    if len(files) == 1:
                        st.session_state[f"fa_file_{key}"] = {"name": files[0].name, "bytes": files[0].read()}
                    elif len(files) > 1:
                        st.session_state[f"fa_file_{key}"] = {"error": "multiple", "names": [f.name for f in files]}

            # ── Assignment table ───────────────────────────────────────────
            LABELS = {"NWAG": "Required", "CW": "Optional"}
            rows_html = ""; n_ok = n_err = 0
            for key in ALL_KEYS:
                val = st.session_state.get(f"fa_file_{key}")
                bh = '<span class="ab-req">Required</span>' if LABELS.get(key) == "Required" else ('<span class="ab-opt">Optional</span>' if LABELS.get(key) == "Optional" else "")
                if val is None:
                    rows_html += f'<div class="arow arow-empty"><span class="aco">{key} {bh}</span><span class="afile">Not uploaded</span><span class="astat astat-empty">—</span></div>'
                elif "error" in val:
                    n_err += 1
                    rows_html += f'<div class="arow arow-error"><span class="aco">{key} {bh}</span><span class="afile afile-err">&#9888;&nbsp; Multiple files: {", ".join(val["names"])}</span><span class="astat astat-err">&#10005;</span></div>'
                else:
                    n_ok += 1
                    rows_html += f'<div class="arow arow-ok"><span class="aco">{key} {bh}</span><span class="afile afile-assigned">{val["name"]}</span><span class="astat astat-ok">&#10003;</span></div>'
            summary = f'{n_ok} assigned' + (f' &nbsp;&middot;&nbsp; <span style="color:#C8102E;font-weight:700;">{n_err} conflict{"s" if n_err>1 else ""}</span>' if n_err else '')
            st.markdown(f'<div class="assign-wrap"><div class="assign-hdr"><span>File Assignment</span><span>{summary}</span></div>{rows_html}</div>', unsafe_allow_html=True)

            if any(st.session_state[f"fa_file_{k}"] for k in ALL_KEYS):
                spacer(8)
                _, clr = st.columns([5, 1])
                with clr:
                    if st.button("Clear all", type="secondary"):
                        for k in ALL_KEYS: st.session_state[f"fa_file_{k}"] = None
                        st.session_state.fa_upload_reset += 1
                        st.session_state.fa_run_status = "idle"
                        st.rerun()

        with R:
            st.markdown('<div class="sec-label">&#9881; &nbsp;Configuration</div>', unsafe_allow_html=True)
            st.markdown('<p class="f-label">&#128193; &nbsp;Save Location</p>', unsafe_allow_html=True)
            typed = st.text_input("save_path", value=st.session_state.fa_save_dir, placeholder="Paste path or click Browse", label_visibility="collapsed")
            if typed != st.session_state.fa_save_dir: st.session_state.fa_save_dir = typed
            if st.button("Browse", key="fa_browse_btn"):
                folder = browse_folder()
                if folder: st.session_state.fa_save_dir = folder; st.rerun()
            if st.session_state.fa_save_dir:
                p = st.session_state.fa_save_dir
                st.markdown(f'<p class="f-ok">&#10003; &nbsp;{("…"+p[-38:]) if len(p)>40 else p}</p>', unsafe_allow_html=True)
            else:
                st.markdown('<p class="f-hint">Browse your device or paste the full folder path</p>', unsafe_allow_html=True)

            spacer(6)
            st.markdown('<p class="f-label">&#128202; &nbsp;Schedule Rating Mod</p>', unsafe_allow_html=True)
            nc, pc = st.columns([3, 1])
            with nc:
                tm = st.number_input("mod_num", min_value=0, max_value=100, value=st.session_state.fa_sched_mod, step=1, label_visibility="collapsed")
                if tm != st.session_state.fa_sched_mod: st.session_state.fa_sched_mod = int(tm)
            with pc:
                st.markdown(f'<div style="display:flex;align-items:center;height:42px;padding-left:4px;"><span style="font-size:22px;font-weight:700;color:#1A5DAB;line-height:1;">{st.session_state.fa_sched_mod}<span style="font-size:13px;font-weight:400;color:#6B7A9E;">%</span></span></div>', unsafe_allow_html=True)
            spacer(6)
            sv = st.slider("mod_slider", 0, 100, value=st.session_state.fa_sched_mod, step=1, format="%d%%", label_visibility="collapsed")
            if sv != st.session_state.fa_sched_mod: st.session_state.fa_sched_mod = sv; st.rerun()
            st.markdown('<p class="f-hint">Rule 417 &middot; State Schedule Rating Maximum Modification Threshold</p>', unsafe_allow_html=True)

            spacer(6)
            st.markdown('<div class="sec-label">&#128203; &nbsp;Readiness</div>', unsafe_allow_html=True)
            has_files = any_req(); save_ok = bool(st.session_state.fa_save_dir)
            nr_now = n_req(); sdv = st.session_state.fa_save_dir; mv = st.session_state.fa_sched_mod
            req_sub  = f"All {len(REQUIRED)} ratebooks uploaded" if all_req() else f"{nr_now} of {len(REQUIRED)} ratebooks uploaded"
            save_sub = (("…"+sdv[-36:]) if len(sdv)>38 else sdv) if save_ok else "Not yet selected"

            def rdy(ok, title, sub):
                d = "dot-ok" if ok else "dot-wait"; i = "&#10003;" if ok else "&#9675;"
                return f'<div class="rdy-row"><div class="rdy-dot {d}">{i}</div><div><div class="rdy-title">{title}</div><div class="rdy-sub">{sub}</div></div></div>'

            nwag_uploaded = has_fa_nwag(); nwag_sub = "Uploaded" if nwag_uploaded else "Required — please upload NWAG"
            st.markdown('<div class="rdy-card">'
                + rdy(nwag_uploaded, 'NWAG Ratebook <span style="font-size:10px;color:#C8102E;font-weight:600;">REQUIRED</span>', nwag_sub)
                + rdy(has_files, f'Other Ratebooks &nbsp;<span style="font-size:10px;color:#6B7A9E;font-weight:400;">{nr_now}/{len(REQUIRED)}</span>', req_sub)
                + rdy(save_ok, "Save location", save_sub)
                + rdy(True, f'Schedule Mod &nbsp;<span style="font-size:10px;color:#6B7A9E;font-weight:400;">{mv}%</span>', "Rule 417 threshold")
                + '</div>', unsafe_allow_html=True)

            nwag_ok = has_fa_nwag(); ready = nwag_ok and save_ok

            if st.session_state.fa_confirm_step == "idle":
                if ready:
                    st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                    if st.button("Create Rate Pages", key="fa_run_btn", use_container_width=True):
                        st.session_state.fa_confirm_step = "confirm"; st.session_state.fa_run_status = "idle"; st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)
                else:
                    missing = (["NWAG ratebook"] if not nwag_ok else []) + (["save location"] if not save_ok else [])
                    st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                    st.button(f"Waiting \u2014 {', '.join(missing)}", key="fa_run_btn_dis", use_container_width=True, disabled=True)
                    st.markdown('</div>', unsafe_allow_html=True)

            elif st.session_state.fa_confirm_step == "confirm":
                st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                st.button("Create Rate Pages", key="fa_run_btn_cfm", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                st.markdown('<div class="warn-box"><div class="wb-head"><span class="wb-icon">⚠️</span><span class="wb-title">Close &amp; save all open Excel files</span></div><p class="wb-body">The builder needs exclusive access to the workbooks. Please save and close any open <code>.xlsx</code> / <code>.xlsm</code> files before proceeding.</p></div>', unsafe_allow_html=True)
                spacer(8)
                bc1, bc2 = st.columns(2)
                with bc1:
                    if st.button("Cancel", key="fa_cancel_btn", use_container_width=True, type="secondary"):
                        st.session_state.fa_confirm_step = "idle"; st.rerun()
                with bc2:
                    if st.button("Proceed", key="fa_proceed_btn", use_container_width=True, type="primary"):
                        st.session_state.fa_confirm_step = "processing"; st.rerun()

            elif st.session_state.fa_confirm_step == "processing":
                st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                st.button("Processing Excel...", key="fa_run_btn_proc", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                loader_ph = st.empty()
                def update_progress(msg):
                    loader_ph.markdown(f'<div class="inline-loader"><div class="spin-ring"></div><div><div class="loader-label">Creating Excel rate pages…</div><div class="loader-sub">{msg}</div></div></div>', unsafe_allow_html=True)
                update_progress("Please wait while the workbooks are processed.")
                from FA.FARatePages import run as run_rate_pages
                try:
                    def _rb(k):
                        f = st.session_state.get(f"fa_file_{k}")
                        return io.BytesIO(f["bytes"]) if f and "error" not in f else None
                    xlsx_out, pdf_out = run_rate_pages(
                        NWAGRatebook=_rb("NWAG"), MMRatebook=_rb("MM"), NACORatebook=_rb("NACO"),
                        NAFFRatebook=_rb("NAFF"), NICOFRatebook=_rb("NICOF"), HICNJRatebook=_rb("HICNJ"),
                        CCMICRatebook=_rb("CCMIC"), CWRatebook=_rb("CW"),
                        folder_selected=st.session_state.fa_save_dir,
                        SchedRatingMod=int(st.session_state.fa_sched_mod) or None,
                        progress_callback=update_progress, skip_pdf=True)
                    st.session_state.fa_xlsx_path = xlsx_out; st.session_state.fa_pdf_path = pdf_out
                    st.session_state.fa_run_status = "success"; st.session_state.fa_pdf_status = "idle"
                except Exception as e:
                    import traceback; traceback.print_exc()
                    st.session_state.fa_run_status = "error"; st.session_state.fa_run_msg = str(e)
                st.session_state.fa_confirm_step = "idle"; st.rerun()

            elif st.session_state.fa_confirm_step == "pdf_processing":
                st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                st.button("Generating PDF...", key="fa_pdf_btn_proc", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                loader_ph2 = st.empty()
                def update_pdf_progress(msg):
                    loader_ph2.markdown(f'<div class="inline-loader"><div class="spin-ring"></div><div><div class="loader-label">Converting to PDF…</div><div class="loader-sub">{msg}</div></div></div>', unsafe_allow_html=True)
                from FA.FARatePages import generate_pdf_only
                try:
                    generate_pdf_only(st.session_state.fa_xlsx_path, st.session_state.fa_pdf_path, progress_callback=update_pdf_progress)
                    st.session_state.fa_pdf_status = "success"
                except Exception as e:
                    import traceback; traceback.print_exc()
                    st.session_state.fa_pdf_status = "error"; st.session_state.fa_run_msg = str(e)
                st.session_state.fa_confirm_step = "idle"; st.rerun()

            if st.session_state.fa_run_status == "success":
                spacer(10)
                st.success(f"&#10003;  Excel created: {Path(st.session_state.fa_xlsx_path).name}")
                if st.session_state.fa_pdf_status != "success":
                    st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                    if st.button("Generate PDF Document", key="fa_gen_pdf_btn", use_container_width=True):
                        st.session_state.fa_confirm_step = "pdf_processing"; st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)
                    if st.session_state.fa_pdf_status == "error":
                        st.error(f"PDF Error: {st.session_state.fa_run_msg}")
                else:
                    st.success(f"&#10003;  PDF created: {Path(st.session_state.fa_pdf_path).name}")
            elif st.session_state.fa_run_status == "error":
                spacer(10); st.error(st.session_state.fa_run_msg)

            spacer(24)
            st.markdown('<div style="padding-top:14px;border-top:1px solid var(--border);"><p style="font-size:10px;color:#8892A4;letter-spacing:0.8px;text-transform:uppercase;text-align:center;margin:0;line-height:1.9;">Nationwide Insurance &nbsp;&middot;&nbsp; FA Analytics Division<br>Internal Use Only</p></div>', unsafe_allow_html=True)

    # ══════════════════════════════════════════════════════════════════════════
    # MULTIPLE STATES MODE
    # ══════════════════════════════════════════════════════════════════════════
    else:
        L, R = st.columns([13, 7], gap="large")

        with L:
            st.markdown('<div class="sec-label">&#128194; &nbsp;Source Folder</div>', unsafe_allow_html=True)
            st.markdown('<p class="f-label">&#128193; &nbsp;Main Ratebooks Folder</p>', unsafe_allow_html=True)
            st.markdown('<p class="f-hint">Select the folder that contains one subfolder per state. Each subfolder must contain that state\'s ratebook files.</p>', unsafe_allow_html=True)
            spacer(4)
            typed_src = st.text_input("multi_src_path", value=st.session_state.fa_multi_src_dir, placeholder="Paste path or click Browse", label_visibility="collapsed", key="fa_multi_src_input")
            if typed_src != st.session_state.fa_multi_src_dir:
                st.session_state.fa_multi_src_dir = typed_src; st.session_state.fa_multi_step = "idle"; st.session_state.fa_multi_results = []; st.session_state.fa_multi_sched_map = {}
            if st.button("Browse", key="fa_browse_src_btn"):
                folder = browse_folder()
                if folder: st.session_state.fa_multi_src_dir = folder; st.session_state.fa_multi_step = "idle"; st.session_state.fa_multi_results = []; st.session_state.fa_multi_sched_map = {}; st.rerun()

            if st.session_state.fa_multi_src_dir:
                src_path = Path(st.session_state.fa_multi_src_dir)
                if src_path.exists() and src_path.is_dir():
                    p = str(src_path)
                    st.markdown(f'<p class="f-ok">&#10003; &nbsp;{("…"+p[-38:]) if len(p)>40 else p}</p>', unsafe_allow_html=True)
                    spacer(14)
                    states = scan_states(src_path)
                    if not states:
                        st.markdown('<p class="f-hint">No state subfolders found in this directory.</p>', unsafe_allow_html=True)
                    else:
                        n_ready  = sum(1 for s in states if s["ready"])
                        n_issues = len(states) - n_ready
                        issue_txt = f' &nbsp;&middot;&nbsp; <span style="color:#C8102E;font-weight:700;">{n_issues} issue{"s" if n_issues>1 else ""}</span>' if n_issues else ''
                        state_rows = ""
                        for s in states:
                            found_str = ", ".join(sorted(s["books"].keys())) or "—"
                            if s["ready"]:
                                state_rows += f'<div class="arow arow-ok" style="grid-template-columns:110px 1fr 28px;"><span class="aco">{s["name"]}</span><span class="afile afile-assigned">{found_str}</span><span class="astat astat-ok">&#10003;</span></div>'
                            elif s["conflicts"]:
                                state_rows += f'<div class="arow arow-error" style="grid-template-columns:110px 1fr 28px;"><span class="aco">{s["name"]}</span><span class="afile afile-err">&#9888;&nbsp; Conflicts: {", ".join(s["conflicts"])}</span><span class="astat astat-err">&#9888;</span></div>'
                            elif not s["has_nwag"]:
                                state_rows += f'<div class="arow arow-error" style="grid-template-columns:110px 1fr 28px;"><span class="aco">{s["name"]}</span><span class="afile afile-err">Missing NWAG &nbsp;({found_str})</span><span class="astat astat-err">&#10005;</span></div>'
                            else:
                                state_rows += f'<div class="arow arow-empty" style="grid-template-columns:110px 1fr 28px;"><span class="aco">{s["name"]}</span><span class="afile">{found_str}</span><span class="astat astat-empty">—</span></div>'
                        st.markdown(f'<div class="assign-wrap"><div class="assign-hdr"><span>States Detected &nbsp;({len(states)})</span><span>{n_ready} ready{issue_txt}</span></div>{state_rows}</div>', unsafe_allow_html=True)
                else:
                    st.markdown('<p style="font-size:11px;color:#C8102E;margin:4px 0;">Path not found or not a directory.</p>', unsafe_allow_html=True)

        with R:
            st.markdown('<div class="sec-label">&#9881; &nbsp;Configuration</div>', unsafe_allow_html=True)
            st.markdown('<p class="f-label">&#128193; &nbsp;Save Location</p>', unsafe_allow_html=True)
            st.markdown('<p class="f-hint">Each state\'s Excel will be saved in <code>Save Location / State /</code></p>', unsafe_allow_html=True)
            spacer(4)
            typed_save = st.text_input("multi_save_path", value=st.session_state.fa_multi_save_dir, placeholder="Paste path or click Browse", label_visibility="collapsed", key="fa_multi_save_input")
            if typed_save != st.session_state.fa_multi_save_dir: st.session_state.fa_multi_save_dir = typed_save
            if st.button("Browse", key="fa_browse_save_btn"):
                folder = browse_folder()
                if folder: st.session_state.fa_multi_save_dir = folder; st.rerun()
            if st.session_state.fa_multi_save_dir:
                p = st.session_state.fa_multi_save_dir
                st.markdown(f'<p class="f-ok">&#10003; &nbsp;{("…"+p[-38:]) if len(p)>40 else p}</p>', unsafe_allow_html=True)
            else:
                st.markdown('<p class="f-hint">Choose where all output files will be saved.</p>', unsafe_allow_html=True)

            spacer(6)
            st.markdown('<p class="f-label">&#128202; &nbsp;Schedule Rating Mod &mdash; Per State</p>', unsafe_allow_html=True)
            st.markdown('<p class="f-hint">Rule 417 &middot; Each state can have its own threshold</p>', unsafe_allow_html=True)
            spacer(4)

            # ── Mode toggle ─────────────────────────────────────────────────
            _sched_opts = ["Upload Excel", "Enter Manually"]
            _sched_idx  = 0 if st.session_state.fa_multi_sched_mode == "upload" else 1
            _sched_pick = st.radio(
                "sched_mode_pick",
                options=_sched_opts,
                index=_sched_idx,
                horizontal=True,
                label_visibility="collapsed",
                key="fa_multi_sched_mode_radio",
            )
            _new_mode = "upload" if _sched_pick == "Upload Excel" else "manual"
            if _new_mode != st.session_state.fa_multi_sched_mode:
                st.session_state.fa_multi_sched_mode = _new_mode
                st.rerun()

            # ── Detect states early for this section ────────────────────────
            _src_ok_sched = bool(st.session_state.fa_multi_src_dir) and Path(st.session_state.fa_multi_src_dir).is_dir()
            _states_sched = scan_states(st.session_state.fa_multi_src_dir) if _src_ok_sched else []

            # ── Upload Excel branch ─────────────────────────────────────────
            if st.session_state.fa_multi_sched_mode == "upload":
                spacer(4)
                st.markdown(
                    '<p class="f-hint"><b>Col A</b> = State name &nbsp;&middot;&nbsp; '
                    '<b>Col B</b> = Schedule Rating % &nbsp;(no header row required).<br>'
                    'Only rows whose state name matches a detected folder are applied.</p>',
                    unsafe_allow_html=True,
                )
                _sched_file = st.file_uploader(
                    "Upload schedule rating Excel",
                    type=["xlsx", "xls"],
                    key="fa_multi_sched_excel_uploader",
                    label_visibility="collapsed",
                )
                if _sched_file is not None:
                    import pandas as _pd
                    try:
                        _df = _pd.read_excel(io.BytesIO(_sched_file.read()), header=None)
                        _new_excel = {}
                        for _, _row in _df.iterrows():
                            try:
                                _sn = str(_row.iloc[0]).strip()
                                _sv = int(float(str(_row.iloc[1]).strip()))
                                if _sn and _sn.lower() not in ("nan", "none", ""):
                                    _new_excel[_sn] = max(0, min(100, _sv))
                            except Exception:
                                pass
                        if _new_excel != st.session_state.fa_multi_sched_excel:
                            st.session_state.fa_multi_sched_excel = _new_excel
                            # Pre-populate sched_map for matched detected states
                            for _s in _states_sched:
                                _nm = _s["name"]
                                if _nm in _new_excel:
                                    st.session_state.fa_multi_sched_map[_nm] = _new_excel[_nm]
                            st.rerun()
                    except Exception as _exc:
                        st.markdown(f'<p style="font-size:11px;color:#C8102E;margin:4px 0;">&#9888; Could not parse file: {_exc}</p>', unsafe_allow_html=True)

            # ── Per-state input grid ─────────────────────────────────────────
            if _states_sched:
                spacer(6)
                _n_set = sum(
                    1 for _s in _states_sched
                    if st.session_state.fa_multi_sched_map.get(_s["name"], 0) > 0
                )
                # Apply any excel defaults not yet in sched_map
                if st.session_state.fa_multi_sched_excel and st.session_state.fa_multi_sched_mode == "upload":
                    for _s in _states_sched:
                        _nm = _s["name"]
                        if _nm not in st.session_state.fa_multi_sched_map and _nm in st.session_state.fa_multi_sched_excel:
                            st.session_state.fa_multi_sched_map[_nm] = st.session_state.fa_multi_sched_excel[_nm]

                st.markdown(
                    f'<div class="assign-hdr" style="border:1px solid var(--border);border-radius:8px 8px 0 0;'
                    f'padding:9px 14px;margin-bottom:0;">'
                    f'<span>Per-State Schedule Rating</span>'
                    f'<span style="color:{"var(--ok-fg)" if _n_set==len(_states_sched) else "var(--muted)"};">'
                    f'{_n_set}&thinsp;/&thinsp;{len(_states_sched)} configured</span></div>',
                    unsafe_allow_html=True,
                )
                st.markdown('<div style="border:1px solid var(--border);border-top:none;border-radius:0 0 8px 8px;overflow:hidden;">', unsafe_allow_html=True)
                for _i, _s in enumerate(_states_sched):
                    _nm  = _s["name"]
                    _exc = st.session_state.fa_multi_sched_excel.get(_nm)
                    _cur = int(st.session_state.fa_multi_sched_map.get(_nm, _exc if _exc is not None else 0))

                    _bg   = "#F9FBF9" if _i % 2 == 0 else "#FFFFFF"
                    _src_badge = ""
                    if _exc is not None and st.session_state.fa_multi_sched_mode == "upload":
                        _src_badge = ' &nbsp;<span style="font-size:8px;font-weight:700;color:var(--ok-fg);letter-spacing:0.5px;text-transform:uppercase;">excel</span>'

                    _lc, _ic, _pc = st.columns([5, 3, 1])
                    with _lc:
                        st.markdown(
                            f'<div style="display:flex;align-items:center;height:38px;padding:0 8px;'
                            f'font-size:12px;font-weight:600;color:var(--text);background:{_bg};">'
                            f'{_nm}{_src_badge}</div>',
                            unsafe_allow_html=True,
                        )
                    with _ic:
                        _nv = st.number_input(
                            f"sr_{_nm}",
                            min_value=0, max_value=100,
                            value=_cur,
                            step=1,
                            key=f"fa_msm_{_nm}",
                            label_visibility="collapsed",
                        )
                        if int(_nv) != st.session_state.fa_multi_sched_map.get(_nm):
                            st.session_state.fa_multi_sched_map[_nm] = int(_nv)
                    with _pc:
                        st.markdown(
                            f'<div style="display:flex;align-items:center;height:38px;font-size:12px;'
                            f'color:var(--muted);">%</div>',
                            unsafe_allow_html=True,
                        )
                st.markdown('</div>', unsafe_allow_html=True)
            elif not _src_ok_sched:
                st.markdown('<p class="f-hint">Select a source folder above to configure per-state values.</p>', unsafe_allow_html=True)
            else:
                st.markdown('<p class="f-hint">No state folders detected yet.</p>', unsafe_allow_html=True)

            spacer(6)
            gen_pdf = st.checkbox("Generate PDF for each state", value=st.session_state.fa_multi_gen_pdf, key="fa_multi_pdf_chk")
            if gen_pdf != st.session_state.fa_multi_gen_pdf: st.session_state.fa_multi_gen_pdf = gen_pdf
            if gen_pdf:
                st.markdown('<p class="f-hint">PDFs saved to <code>Save Location / PDF /</code></p>', unsafe_allow_html=True)

            spacer(6)
            st.markdown('<div class="sec-label">&#128203; &nbsp;Readiness</div>', unsafe_allow_html=True)
            src_ok      = bool(st.session_state.fa_multi_src_dir) and Path(st.session_state.fa_multi_src_dir).is_dir()
            save_ok_m   = bool(st.session_state.fa_multi_save_dir)
            states_list = scan_states(st.session_state.fa_multi_src_dir) if src_ok else []
            n_ready_m   = sum(1 for s in states_list if s["ready"])
            ready_m     = src_ok and save_ok_m and n_ready_m > 0

            def rdy(ok, title, sub):
                d = "dot-ok" if ok else "dot-wait"; i = "&#10003;" if ok else "&#9675;"
                return f'<div class="rdy-row"><div class="rdy-dot {d}">{i}</div><div><div class="rdy-title">{title}</div><div class="rdy-sub">{sub}</div></div></div>'

            src_sub  = (f"{len(states_list)} folders, {n_ready_m} ready" if states_list else "No states found") if src_ok else "Not selected"
            save_sub = (("…"+st.session_state.fa_multi_save_dir[-36:]) if len(st.session_state.fa_multi_save_dir)>38 else st.session_state.fa_multi_save_dir) if save_ok_m else "Not yet selected"
            st.markdown('<div class="rdy-card">'
                + rdy(src_ok and bool(states_list), "Source Folder", src_sub)
                + rdy(n_ready_m > 0, f'States Ready &nbsp;<span style="font-size:10px;color:#6B7A9E;">{n_ready_m}/{len(states_list)}</span>', f"{n_ready_m} state{'s' if n_ready_m!=1 else ''} with valid NWAG ratebook")
                + rdy(save_ok_m, "Save Location", save_sub)
                + rdy(True, f'Schedule Mod &nbsp;<span style="font-size:10px;color:#6B7A9E;">Per State</span>', f'{sum(1 for s in states_list if st.session_state.fa_multi_sched_map.get(s["name"],0)>0)} of {len(states_list)} states configured' if states_list else "No states detected")
                + '</div>', unsafe_allow_html=True)

            if st.session_state.fa_multi_step == "idle":
                if ready_m:
                    st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                    if st.button(f"Create Rate Pages for {n_ready_m} State{'s' if n_ready_m!=1 else ''}", key="fa_multi_run_btn", use_container_width=True):
                        st.session_state.fa_multi_step = "confirm"; st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)
                else:
                    missing_m = (["source folder"] if not src_ok else (["no ready states"] if not n_ready_m else [])) + (["save location"] if not save_ok_m else [])
                    st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                    st.button(f"Waiting \u2014 {', '.join(missing_m)}", key="fa_multi_run_dis", use_container_width=True, disabled=True)
                    st.markdown('</div>', unsafe_allow_html=True)

            elif st.session_state.fa_multi_step == "confirm":
                st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                st.button(f"Create Rate Pages for {n_ready_m} State{'s' if n_ready_m!=1 else ''}", key="fa_multi_run_cfm", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                st.markdown('<div class="warn-box"><div class="wb-head"><span class="wb-icon">⚠️</span><span class="wb-title">Close &amp; save all open Excel files</span></div><p class="wb-body">The builder needs exclusive access to all workbooks. Please save and close any open <code>.xlsx</code> / <code>.xlsm</code> files before proceeding.</p></div>', unsafe_allow_html=True)
                spacer(8)
                mc1, mc2 = st.columns(2)
                with mc1:
                    if st.button("Cancel", key="fa_multi_cancel_btn", use_container_width=True, type="secondary"):
                        st.session_state.fa_multi_step = "idle"; st.rerun()
                with mc2:
                    if st.button("Proceed", key="fa_multi_proceed_btn", use_container_width=True, type="primary"):
                        st.session_state.fa_multi_step = "processing"; st.rerun()

            elif st.session_state.fa_multi_step == "processing":
                st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                st.button("Processing states...", key="fa_multi_proc_btn", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)

                from FA.FARatePages import run as run_rate_pages, generate_pdf_only
                src_path_m   = Path(st.session_state.fa_multi_src_dir)
                save_path_m  = Path(st.session_state.fa_multi_save_dir)
                states_to_run = [s for s in scan_states(src_path_m) if s["ready"]]
                pdf_dir = save_path_m / "PDF"
                if st.session_state.fa_multi_gen_pdf: pdf_dir.mkdir(parents=True, exist_ok=True)

                prog_bar    = st.progress(0.0)
                state_ph    = st.empty()
                results = []

                for idx, s in enumerate(states_to_run):
                    sname = s["name"]
                    state_ph.markdown(f'<div class="multi-progress-card"><div class="mp-label">Processing</div><div class="mp-state">{sname}</div><div class="mp-count">{idx+1} of {len(states_to_run)}</div></div>', unsafe_allow_html=True)
                    out_dir = save_path_m / sname
                    out_dir.mkdir(parents=True, exist_ok=True)
                    def _p(k): files = s["books"].get(k); return files[0] if files and len(files)==1 else None
                    try:
                        xlsx_out, _ = run_rate_pages(
                            NWAGRatebook=_p("NWAG"), MMRatebook=_p("MM"), NACORatebook=_p("NACO"),
                            NAFFRatebook=_p("NAFF"), NICOFRatebook=_p("NICOF"), HICNJRatebook=_p("HICNJ"),
                            CCMICRatebook=_p("CCMIC"), CWRatebook=None,
                            folder_selected=str(out_dir), SchedRatingMod=int(st.session_state.fa_multi_sched_map.get(sname, 0)) or None, skip_pdf=True)
                        pdf_out = None
                        if st.session_state.fa_multi_gen_pdf:
                            pdf_file = pdf_dir / (Path(xlsx_out).stem + ".pdf")
                            generate_pdf_only(xlsx_out, str(pdf_file))
                            pdf_out = str(pdf_file)
                        results.append({"state": sname, "xlsx": xlsx_out, "pdf": pdf_out, "error": None})
                    except Exception as e:
                        import traceback; traceback.print_exc()
                        results.append({"state": sname, "xlsx": None, "pdf": None, "error": str(e)})
                    prog_bar.progress((idx + 1) / len(states_to_run))

                state_ph.empty()
                st.session_state.fa_multi_results = results
                st.session_state.fa_multi_step = "done"
                st.rerun()

            elif st.session_state.fa_multi_step == "done":
                results   = st.session_state.fa_multi_results
                n_success = sum(1 for r in results if not r["error"])
                n_failed  = len(results) - n_success
                if n_failed == 0:
                    st.success(f"&#10003;  All {n_success} state{'s' if n_success!=1 else ''} completed successfully")
                else:
                    st.warning(f"{n_success} completed &nbsp;&middot;&nbsp; {n_failed} failed")
                result_rows = ""
                for r in results:
                    if r["error"]:
                        result_rows += f'<div class="arow arow-error"><span class="aco">{r["state"]}</span><span class="afile afile-err">{str(r["error"])[:70]}</span><span class="astat astat-err">&#10005;</span></div>'
                    else:
                        pdf_tag = ' &nbsp;<span style="color:var(--ok-fg);font-size:10px;">+ PDF</span>' if r["pdf"] else ''
                        result_rows += f'<div class="arow arow-ok"><span class="aco">{r["state"]}</span><span class="afile afile-assigned">{Path(r["xlsx"]).name}{pdf_tag}</span><span class="astat astat-ok">&#10003;</span></div>'
                st.markdown(f'<div class="assign-wrap"><div class="assign-hdr"><span>Results</span><span>{n_success}/{len(results)} completed</span></div>{result_rows}</div>', unsafe_allow_html=True)
                spacer(8)
                if st.button("Start Over", key="fa_multi_reset_btn", type="secondary"):
                    st.session_state.fa_multi_step = "idle"; st.session_state.fa_multi_results = []; st.rerun()

            spacer(24)
            st.markdown('<div style="padding-top:14px;border-top:1px solid var(--border);"><p style="font-size:10px;color:#8892A4;letter-spacing:0.8px;text-transform:uppercase;text-align:center;margin:0;line-height:1.9;">Nationwide Insurance &nbsp;&middot;&nbsp; FA Analytics Division<br>Internal Use Only</p></div>', unsafe_allow_html=True)


# ─── BOP (Business Owners Policy — All Programs) ─────────────────────────────
elif active_lob == "Business Owners Policy":

    # ── Mode toggle ───────────────────────────────────────────────────────────
    # Mirrors Business Auto's "Individual State" / "Small & Middle Market"
    # toggle. Both modes share the exact same page below (version toggle,
    # program selection, config, readiness, Create Rate Pages) — only the
    # ratebook upload widgets differ (see the "with L:" block). Small Market
    # looks tables up Small Market -> Applies to All -> Countrywide, lists
    # the Company Deviation Factor sheet's companies in the footers and adds
    # Rating Plans Table 96.C (see BOP/BOPRatePages.py).
    bop_mode = st.session_state.bop_mode
    bmc1, bmc2, _ = st.columns([2, 2, 8])
    with bmc1:
        if st.button("Individual Company", key="bop_btn_ind", use_container_width=True,
                     type="primary" if bop_mode == "individual" else "secondary"):
            if bop_mode != "individual":
                st.session_state.bop_mode = "individual"; st.rerun()
    with bmc2:
        if st.button("Small Market", key="bop_btn_sm", use_container_width=True,
                     type="primary" if bop_mode == "small_market" else "secondary"):
            if bop_mode != "small_market":
                st.session_state.bop_mode = "small_market"; st.rerun()
    spacer(16)

    # _bop_valid/n_bop_req/all_bop_req read the mode-appropriate file keys —
    # bop_file_{k} (NGIC/CW/…) for Individual Company, bop_sm_file_{k}
    # (SM/ATA/CW) for Small Market — so the readiness card and Create button
    # below behave the same way in both modes.
    BOP_ACTIVE_REQUIRED = BOP_REQUIRED if bop_mode == "individual" else ["SM", "ATA"]

    def _bop_valid(k):
        prefix = "bop_file_" if bop_mode == "individual" else "bop_sm_file_"
        v = st.session_state.get(f"{prefix}{k}")
        return v is not None and "error" not in v

    def n_bop_req():   return sum(1 for k in BOP_ACTIVE_REQUIRED if _bop_valid(k))
    def all_bop_req(): return n_bop_req() == len(BOP_ACTIVE_REQUIRED)

    # ── Version toggle ──────────────────────────────────────────────────────
    # Mirrors the two "Create BP2.0 / Create Pre 2.0" buttons in the old
    # desktop tool. Both versions have a working backend now.
    st.markdown('<div class="sec-label">&#128209; &nbsp;Rate Page Version</div>', unsafe_allow_html=True)
    vc0, vc1, vc2, vc4, _ = st.columns([2, 2, 2, 3, 5])
    with vc0:
        if st.button("Default", key="bop_ver_default", use_container_width=True,
                     type="primary" if st.session_state.bop_version == "Default" else "secondary"):
            if st.session_state.bop_version != "Default":
                st.session_state.bop_version = "Default"; st.rerun()
    with vc1:
        if st.button("BP-2.0", key="bop_ver_20", use_container_width=True,
                     type="primary" if st.session_state.bop_version == "2.0" else "secondary"):
            if st.session_state.bop_version != "2.0":
                st.session_state.bop_version = "2.0"; st.session_state.bop_appetite = True; st.rerun()
    with vc2:
        if st.button("Pre 2.0", key="bop_ver_pre", use_container_width=True,
                     type="primary" if st.session_state.bop_version == "pre2.0" else "secondary"):
            if st.session_state.bop_version != "pre2.0":
                st.session_state.bop_version = "pre2.0"; st.session_state.bop_appetite = True; st.rerun()
    with vc4:
        is_default = st.session_state.bop_version == "Default"
        if is_default:
            st.session_state.bop_appetite = False
        st.checkbox("Add Appetite pages", key="bop_appetite", disabled=is_default,
                     help="Add each program's Appetite-only pages on top of the selected version.")
    if st.session_state.bop_version == "Default":
        st.markdown('<p class="f-hint">Version and Appetite are chosen automatically per state from the "Version By State" tab in BOP Input File.xlsx.</p>', unsafe_allow_html=True)
    spacer(10)

    # ── Program selection ────────────────────────────────────────────────────
    # Check one or more programs; "Select all" overrides the individual boxes.
    # Every checked program is built in ONE run (the ratebooks are opened and
    # extracted once), each saved as its own xlsx.
    st.markdown('<div class="sec-label">&#128218; &nbsp;Programs to Build</div>', unsafe_allow_html=True)
    st.markdown('<div class="bop-prog-grid">', unsafe_allow_html=True)

    sel_all_col, _ = st.columns([2, 10])
    with sel_all_col:
        sel_all = st.checkbox("Select all", key="bop_prog_select_all",
                              value=st.session_state.bop_sel_all_store,
                              help="Build every available program in one run")
    st.session_state.bop_sel_all_store = sel_all

    # Wrapped in fixed-size rows (not one row of len(programs) columns) so
    # each checkbox keeps enough width for its label to stay on one line
    # regardless of how many programs exist.
    PROGS_PER_ROW = 7
    individually_checked = []
    for row_start in range(0, len(BOP_AVAILABLE_PROGRAMS), PROGS_PER_ROW):
        row_progs = BOP_AVAILABLE_PROGRAMS[row_start:row_start + PROGS_PER_ROW]
        row_cols = st.columns(PROGS_PER_ROW)
        for col, prog_name in zip(row_cols, row_progs):
            with col:
                chk = st.checkbox(prog_name, key=f"bop_prog_chk_{prog_name.replace(' ', '_')}",
                                  value=(prog_name in st.session_state.bop_programs_store),
                                  disabled=sel_all)
            if chk:
                individually_checked.append(prog_name)
    st.markdown('</div>', unsafe_allow_html=True)
    # Individual picks survive toggling "Select all" off again.
    st.session_state.bop_programs_store = individually_checked
    st.session_state.bop_programs = list(BOP_AVAILABLE_PROGRAMS) if sel_all else individually_checked
    if not st.session_state.bop_programs:
        st.markdown('<p class="f-hint">&#9888; Select at least one program to build.</p>', unsafe_allow_html=True)
    spacer(16)

    L, R = st.columns([13, 7], gap="large")

    with L:
        st.markdown('<div class="sec-label">&#128194; &nbsp;Proposed Ratebooks</div>', unsafe_allow_html=True)
        st.markdown('<p class="f-hint">All programs listed below as <b>Available</b> can be built today.</p>', unsafe_allow_html=True)
        spacer(4)

        if bop_mode == "individual":
            uploaded = st.file_uploader(
                "Select all ratebook files at once — filenames must contain the company code (NGIC, CW, MM, NACO, …)",
                type=["xlsx", "xlsm", "xls"],
                accept_multiple_files=True,
                key=f"bop_multi_up_{st.session_state.bop_upload_reset}",
            )

            # ── Auto-detect & assign ───────────────────────────────────────────
            if uploaded:
                grouped = {}
                for f in uploaded:
                    name_up = f.name.upper()
                    matched = next((k for k in BOP_DETECT_ORDER if k in name_up), None)
                    grouped.setdefault(matched or "NGIC", []).append(f)
                for key in BOP_ALL_KEYS:
                    files = grouped.get(key, [])
                    if len(files) == 1:
                        st.session_state[f"bop_file_{key}"] = {"name": files[0].name, "bytes": files[0].read()}
                    elif len(files) > 1:
                        st.session_state[f"bop_file_{key}"] = {"error": "multiple", "names": [f.name for f in files]}

            # ── Assignment table ────────────────────────────────────────────────
            # CW falls back to a static network copy (BOP_CW_RATEBOOK_DEFAULT) if
            # not uploaded, same as Business Auto — so it's optional, not required.
            LABELS = {"NGIC": "Required", "CW": "Optional"}
            rows_html = ""; n_ok = n_err = 0
            for key in BOP_ALL_KEYS:
                val = st.session_state.get(f"bop_file_{key}")
                bh = '<span class="ab-req">Required</span>' if LABELS.get(key) == "Required" else ('<span class="ab-opt">Optional</span>' if LABELS.get(key) == "Optional" else "")
                if val is None:
                    rows_html += f'<div class="arow arow-empty"><span class="aco">{key} {bh}</span><span class="afile">Not uploaded</span><span class="astat astat-empty">—</span></div>'
                elif "error" in val:
                    n_err += 1
                    rows_html += f'<div class="arow arow-error"><span class="aco">{key} {bh}</span><span class="afile afile-err">&#9888;&nbsp; Multiple files: {", ".join(val["names"])}</span><span class="astat astat-err">&#10005;</span></div>'
                else:
                    n_ok += 1
                    rows_html += f'<div class="arow arow-ok"><span class="aco">{key} {bh}</span><span class="afile afile-assigned">{val["name"]}</span><span class="astat astat-ok">&#10003;</span></div>'
            summary = f'{n_ok} assigned' + (f' &nbsp;&middot;&nbsp; <span style="color:#C8102E;font-weight:700;">{n_err} conflict{"s" if n_err>1 else ""}</span>' if n_err else '')
            st.markdown(f'<div class="assign-wrap"><div class="assign-hdr"><span>File Assignment</span><span>{summary}</span></div>{rows_html}</div>', unsafe_allow_html=True)

            if any(st.session_state[f"bop_file_{k}"] for k in BOP_ALL_KEYS):
                spacer(8)
                _, clr = st.columns([5, 1])
                with clr:
                    if st.button("Clear all", type="secondary", key="bop_clear_btn"):
                        for k in BOP_ALL_KEYS: st.session_state[f"bop_file_{k}"] = None
                        st.session_state.bop_upload_reset += 1
                        st.session_state.bop_run_status = "idle"
                        st.rerun()

        else:
            # ── Small Market: 3 dedicated uploaders instead of the combined
            # multi-file picker — everything else on this page (version,
            # programs, config, readiness, Create Rate Pages) is unchanged.
            uploaded_bop_sm = st.file_uploader(
                "Select the Small Market ratebook file",
                type=["xlsx", "xlsm", "xls"],
                accept_multiple_files=False,
                key=f"bop_sm_upload_{st.session_state.bop_sm_upload_reset}",
            )
            if uploaded_bop_sm:
                st.session_state["bop_sm_file_SM"] = {"name": uploaded_bop_sm.name, "bytes": uploaded_bop_sm.read()}

            spacer(4)
            uploaded_bop_ata = st.file_uploader(
                "Select the Applies to All / State ratebook file",
                type=["xlsx", "xlsm", "xls"],
                accept_multiple_files=False,
                key=f"bop_sm_ata_upload_{st.session_state.bop_sm_upload_reset}",
            )
            if uploaded_bop_ata:
                st.session_state["bop_sm_file_ATA"] = {"name": uploaded_bop_ata.name, "bytes": uploaded_bop_ata.read()}

            spacer(4)
            uploaded_bop_cw = st.file_uploader(
                "Select the Countrywide ratebook file (optional)",
                type=["xlsx", "xlsm", "xls"],
                accept_multiple_files=False,
                key=f"bop_sm_cw_upload_{st.session_state.bop_sm_upload_reset}",
            )
            if uploaded_bop_cw:
                st.session_state["bop_sm_file_CW"] = {"name": uploaded_bop_cw.name, "bytes": uploaded_bop_cw.read()}

            LABELS_SM = {"SM": "Small Market", "ATA": "Applies to All / State", "CW": "Countrywide"}
            REQUIRED_SM = {"SM", "ATA"}
            rows_html = ""; n_ok = 0
            for key in ("SM", "ATA", "CW"):
                val = st.session_state.get(f"bop_sm_file_{key}")
                bh = '<span class="ab-req">Required</span>' if key in REQUIRED_SM else '<span class="ab-opt">Optional</span>'
                label = LABELS_SM[key]
                if val is None:
                    rows_html += f'<div class="arow arow-empty"><span class="aco">{label} {bh}</span><span class="afile">Not uploaded</span><span class="astat astat-empty">—</span></div>'
                else:
                    n_ok += 1
                    rows_html += f'<div class="arow arow-ok"><span class="aco">{label} {bh}</span><span class="afile afile-assigned">{val["name"]}</span><span class="astat astat-ok">&#10003;</span></div>'
            st.markdown(f'<div class="assign-wrap"><div class="assign-hdr"><span>File Assignment</span><span>{n_ok} assigned</span></div>{rows_html}</div>', unsafe_allow_html=True)

            if any(st.session_state.get(f"bop_sm_file_{k}") for k in ("SM", "ATA", "CW")):
                spacer(8)
                _, clr = st.columns([5, 1])
                with clr:
                    if st.button("Clear all", type="secondary", key="bop_sm_clear_btn"):
                        for k in ("SM", "ATA", "CW"): st.session_state[f"bop_sm_file_{k}"] = None
                        st.session_state.bop_sm_upload_reset += 1
                        st.session_state.bop_run_status = "idle"
                        st.rerun()

        # ── Programs ─────────────────────────────────────────────────────────
        # The BOP programs from the old desktop tool, shown for visibility.
        # Available ones are driven by the checkboxes above; the rest are
        # read-only status rows until they're built out. (The old tool's
        # "Individual Programs" option is superseded by "Select all".)
        spacer(14)
        BOP_PROGRAMS = [
            ("All Programs",         True,  "Available"),
            ("All Peril",            True,  "Available"),
            ("Hab",                  True,  "Available"),
            ("Auto Service",         True,  "Available"),
            ("Food Service",         True,  "Available"),
            ("Office",               True,  "Available"),
            ("Retail",               True,  "Available"),
            ("Service",              True,  "Available"),
            ("Wholesale",            True,  "Available"),
            ("Optional Coverages",   True,  "Available"),
            ("Rating Plans",         True,  "Available"),
            ("Class Modifier",       True,  "Available"),
            ("Common Rules",         True,  "Available"),
            ("Additional Rules",     True,  "Available"),
        ]
        prog_rows = ""
        for name, active, note in BOP_PROGRAMS:
            if active and name in st.session_state.bop_programs:
                prog_rows += f'<div class="arow arow-ok"><span class="aco">{name}</span><span class="afile afile-assigned">Selected — will be built</span><span class="astat astat-ok">&#10003;</span></div>'
            elif active:
                prog_rows += f'<div class="arow arow-ok"><span class="aco">{name}</span><span class="afile afile-assigned">Available — tick its checkbox above</span><span class="astat astat-ok">&#10003;</span></div>'
            else:
                prog_rows += f'<div class="arow arow-empty"><span class="aco">{name}</span><span class="afile">{note}</span><span class="astat astat-empty">—</span></div>'
        n_avail = sum(1 for _, a, _ in BOP_PROGRAMS if a)
        st.markdown(f'<div class="assign-wrap"><div class="assign-hdr"><span>Programs</span><span>{n_avail} of {len(BOP_PROGRAMS)} available</span></div>{prog_rows}</div>', unsafe_allow_html=True)

    with R:
        st.markdown('<div class="sec-label">&#9881; &nbsp;Configuration</div>', unsafe_allow_html=True)
        st.markdown('<p class="f-label">&#128193; &nbsp;Save Location</p>', unsafe_allow_html=True)
        typed = st.text_input("bop_save_path", value=st.session_state.bop_save_dir, placeholder="Paste path or click Browse", label_visibility="collapsed")
        if typed != st.session_state.bop_save_dir: st.session_state.bop_save_dir = typed
        if st.button("Browse", key="bop_browse_btn"):
            folder = browse_folder()
            if folder: st.session_state.bop_save_dir = folder; st.rerun()
        if st.session_state.bop_save_dir:
            p = st.session_state.bop_save_dir
            st.markdown(f'<p class="f-ok">&#10003; &nbsp;{("…"+p[-38:]) if len(p)>40 else p}</p>', unsafe_allow_html=True)
        else:
            st.markdown('<p class="f-hint">Browse your device or paste the full folder path</p>', unsafe_allow_html=True)

        spacer(6)
        st.markdown('<p class="f-label">&#128202; &nbsp;IRPM Credit / Debit</p>', unsafe_allow_html=True)
        st.markdown('<p class="f-hint">Feeds Rating Plans\' State Individual Risk Premium Modification Plan table (RPMP) — ignored unless Rating Plans is selected above.</p>', unsafe_allow_html=True)
        ic1, ic2 = st.columns(2)
        with ic1:
            st.number_input("IRPM Credit %", min_value=0.0, max_value=100.0, step=0.1, key="bop_irpm_credit")
        with ic2:
            st.number_input("IRPM Debit %", min_value=0.0, max_value=100.0, step=0.1, key="bop_irpm_debit")

        spacer(6)
        st.markdown('<div class="sec-label">&#128203; &nbsp;Readiness</div>', unsafe_allow_html=True)
        save_ok = bool(st.session_state.bop_save_dir)
        nr_now = n_bop_req()
        req_sub = f"All {len(BOP_ACTIVE_REQUIRED)} required ratebooks uploaded" if all_bop_req() else f"{nr_now} of {len(BOP_ACTIVE_REQUIRED)} required ratebooks uploaded"
        sdv = st.session_state.bop_save_dir
        save_sub = (("…"+sdv[-36:]) if len(sdv)>38 else sdv) if save_ok else "Not yet selected"
        progs_ok = bool(st.session_state.bop_programs)
        progs_sub = ", ".join(st.session_state.bop_programs) if progs_ok else "Not yet selected"

        def rdy(ok, title, sub):
            d = "dot-ok" if ok else "dot-wait"; i = "&#10003;" if ok else "&#9675;"
            return f'<div class="rdy-row"><div class="rdy-dot {d}">{i}</div><div><div class="rdy-title">{title}</div><div class="rdy-sub">{sub}</div></div></div>'

        st.markdown('<div class="rdy-card">'
            + rdy(progs_ok, f'Program(s) Selected &nbsp;<span style="font-size:10px;color:#6B7A9E;font-weight:400;">{len(st.session_state.bop_programs)}/{len(BOP_AVAILABLE_PROGRAMS)}</span>', progs_sub)
            + rdy(all_bop_req(), f'Required Ratebooks &nbsp;<span style="font-size:10px;color:#6B7A9E;font-weight:400;">{nr_now}/{len(BOP_ACTIVE_REQUIRED)}</span>', req_sub)
            + rdy(save_ok, "Save location", save_sub)
            + '</div>', unsafe_allow_html=True)

        ready = all_bop_req() and save_ok and bool(st.session_state.bop_programs)

        if st.session_state.bop_confirm_step == "idle":
            if ready:
                st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                if st.button("Create Rate Pages", key="bop_run_btn", use_container_width=True):
                    st.session_state.bop_confirm_step = "confirm"; st.session_state.bop_run_status = "idle"; st.rerun()
                st.markdown('</div>', unsafe_allow_html=True)
            else:
                missing_ratebooks = [f"{k} ratebook" for k in BOP_ACTIVE_REQUIRED if not _bop_valid(k)]
                missing = missing_ratebooks \
                        + (["save location"] if not save_ok else []) \
                        + (["program selection"] if not st.session_state.bop_programs else [])
                st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                st.button(f"Waiting — {', '.join(missing)}", key="bop_run_btn_dis", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)

        elif st.session_state.bop_confirm_step == "confirm":
            st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
            st.button("Create Rate Pages", key="bop_run_btn_cfm", use_container_width=True, disabled=True)
            st.markdown('</div>', unsafe_allow_html=True)
            st.markdown('<div class="warn-box"><div class="wb-head"><span class="wb-icon">⚠️</span><span class="wb-title">Close &amp; save all open Excel files</span></div><p class="wb-body">The builder needs exclusive access to the workbooks. Please save and close any open <code>.xlsx</code> / <code>.xlsm</code> files before proceeding.</p></div>', unsafe_allow_html=True)
            spacer(8)
            bc1, bc2 = st.columns(2)
            with bc1:
                if st.button("Cancel", key="bop_cancel_btn", use_container_width=True, type="secondary"):
                    st.session_state.bop_confirm_step = "idle"; st.rerun()
            with bc2:
                if st.button("Proceed", key="bop_proceed_btn", use_container_width=True, type="primary"):
                    st.session_state.bop_confirm_step = "processing"; st.rerun()

        elif st.session_state.bop_confirm_step == "processing":
            st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
            st.button("Processing Excel...", key="bop_run_btn_proc", use_container_width=True, disabled=True)
            st.markdown('</div>', unsafe_allow_html=True)
            loader_ph = st.empty()
            def update_progress(msg):
                loader_ph.markdown(f'<div class="inline-loader"><div class="spin-ring"></div><div><div class="loader-label">Creating Excel rate pages…</div><div class="loader-sub">{msg}</div></div></div>', unsafe_allow_html=True)
            update_progress("Please wait while the workbooks are processed.")
            from BOP.BOPRatePages import run as run_bop_rate_pages
            try:
                _pfx = "bop_file_" if bop_mode == "individual" else "bop_sm_file_"
                def _rb(k):
                    f = st.session_state.get(f"{_pfx}{k}")
                    return io.BytesIO(f["bytes"]) if f and "error" not in f else None
                built_programs = list(st.session_state.bop_programs)
                # Small Market: SM -> ATA -> CW only (no NGIC/MM/... ratebooks).
                _sm_kwargs = dict(SMRatebook=_rb("SM"), ATARatebook=_rb("ATA")) if bop_mode == "small_market" else {}
                xlsx_outs, pdf_outs, resolved_version, resolved_appetite = run_bop_rate_pages(
                    NGICRatebook=_rb("NGIC"), CWRatebook=_rb("CW"), MMRatebook=_rb("MM"),
                    NACORatebook=_rb("NACO"), NAFFRatebook=_rb("NAFF"), NICOFRatebook=_rb("NICOF"),
                    HICNJRatebook=_rb("HICNJ"), **_sm_kwargs,
                    folder_selected=st.session_state.bop_save_dir,
                    progress_callback=update_progress, skip_pdf=True,
                    version=st.session_state.bop_version,
                    appetite=st.session_state.bop_appetite,
                    program=built_programs,
                    irpm_credit=st.session_state.bop_irpm_credit / 100.0,
                    irpm_debit=st.session_state.bop_irpm_debit / 100.0)
                st.session_state.bop_xlsx_paths = xlsx_outs; st.session_state.bop_pdf_paths = pdf_outs
                # run() can build fewer programs than requested (e.g. Hab for a state
                # without it) — keep built_programs aligned with the output files.
                _outs = xlsx_outs if isinstance(xlsx_outs, list) else [xlsx_outs]
                built_programs = [next((p for p in built_programs if f" BOP {p} Rate Pages" in os.path.basename(x)), None) for x in _outs]
                st.session_state.bop_built_programs = built_programs
                # Store the *resolved* version/appetite (e.g. "Default" ->
                # "2.0"/True for that state's ratebook) — the PDF step's
                # TRDEF-exclusion check below needs the actual version
                # built, not "Default".
                st.session_state.bop_built_version = resolved_version
                st.session_state.bop_built_appetite = resolved_appetite
                st.session_state.bop_run_status = "success"; st.session_state.bop_pdf_status = "idle"
                st.session_state.bop_pdf_final_paths = []
                st.session_state.bop_terr_pdf_status = "idle"; st.session_state.bop_terr_pdf_paths = []
            except Exception as e:
                import traceback; traceback.print_exc()
                st.session_state.bop_run_status = "error"; st.session_state.bop_run_msg = str(e)
            st.session_state.bop_confirm_step = "idle"; st.rerun()

        elif st.session_state.bop_confirm_step == "pdf_processing":
            st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
            st.button("Generating PDF...", key="bop_pdf_btn_proc", use_container_width=True, disabled=True)
            st.markdown('</div>', unsafe_allow_html=True)
            loader_ph2 = st.empty()
            def update_pdf_progress(msg):
                loader_ph2.markdown(f'<div class="inline-loader"><div class="spin-ring"></div><div><div class="loader-label">Converting to PDF…</div><div class="loader-sub">{msg}</div></div></div>', unsafe_allow_html=True)
            from BOP.BOPRatePages import generate_pdf_only, TERRITORY_DEFS_SHEET
            try:
                n_pdf = len(st.session_state.bop_xlsx_paths)
                built_programs = st.session_state.bop_built_programs
                built_version = st.session_state.bop_built_version
                max_mb = st.session_state.bop_pdf_max_mb_store
                final_paths = []
                for i, (xp, pp) in enumerate(zip(st.session_state.bop_xlsx_paths, st.session_state.bop_pdf_paths), start=1):
                    def _cb(msg, _i=i, _n=n_pdf):
                        update_pdf_progress(f"[{_i}/{_n}] {msg}" if _n > 1 else msg)
                    # The "All Programs" (2.0) workbook's Territory Definitions
                    # sheet is huge and optional — leave it out of the main
                    # PDF here; the user can generate it separately below.
                    prog_name = built_programs[i - 1] if i - 1 < len(built_programs) else None
                    exclude = [TERRITORY_DEFS_SHEET] if (prog_name == "All Programs" and built_version == "2.0") else None
                    final_paths.extend(generate_pdf_only(xp, pp, progress_callback=_cb,
                                                          exclude_sheets=exclude, max_pdf_mb=max_mb))
                st.session_state.bop_pdf_final_paths = final_paths
                st.session_state.bop_pdf_status = "success"
            except Exception as e:
                import traceback; traceback.print_exc()
                st.session_state.bop_pdf_status = "error"; st.session_state.bop_run_msg = str(e)
            st.session_state.bop_confirm_step = "idle"; st.rerun()

        elif st.session_state.bop_confirm_step == "terr_pdf_processing":
            st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
            st.button("Generating Territory Definitions PDF...", key="bop_terr_pdf_btn_proc", use_container_width=True, disabled=True)
            st.markdown('</div>', unsafe_allow_html=True)
            loader_ph3 = st.empty()
            def update_terr_progress(msg):
                loader_ph3.markdown(f'<div class="inline-loader"><div class="spin-ring"></div><div><div class="loader-label">Converting Territory Definitions…</div><div class="loader-sub">{msg}</div></div></div>', unsafe_allow_html=True)
            from BOP.BOPRatePages import generate_territory_defs_pdf
            try:
                idx = st.session_state.bop_built_programs.index("All Programs")
                xp = st.session_state.bop_xlsx_paths[idx]
                out_pdfs = generate_territory_defs_pdf(xp, progress_callback=update_terr_progress,
                                                        max_pdf_mb=st.session_state.bop_pdf_max_mb_store)
                st.session_state.bop_terr_pdf_paths = out_pdfs
                st.session_state.bop_terr_pdf_status = "success"
            except Exception as e:
                import traceback; traceback.print_exc()
                st.session_state.bop_terr_pdf_status = "error"; st.session_state.bop_terr_pdf_msg = str(e)
            st.session_state.bop_confirm_step = "idle"; st.rerun()

        if st.session_state.bop_run_status == "success":
            spacer(10)
            for xp in st.session_state.bop_xlsx_paths:
                st.success(f"&#10003;  Excel created: {Path(xp).name}")
            if st.session_state.bop_pdf_status != "success":
                n_files = len(st.session_state.bop_xlsx_paths)
                pdf_label = "Generate PDF Documents" if n_files > 1 else "Generate PDF Document"
                st.markdown('<p class="f-label">&#128202; &nbsp;Max PDF Size (MB, optional)</p>', unsafe_allow_html=True)
                st.markdown('<p class="f-hint">Leave blank to generate a single PDF, as today. If a generated PDF ends up larger than this, it\'s split into "_part1", "_part2", etc., each under the limit — a sheet\'s pages stay together in one part whenever they fit.</p>', unsafe_allow_html=True)
                st.number_input(
                    "Max PDF size (MB)", min_value=0.1, step=1.0,
                    key="bop_pdf_max_mb", label_visibility="collapsed",
                    placeholder="No limit — single PDF",
                )
                # Mirror into the plain (non-widget) store every run this
                # renders — see the setdefault comment above for why reading
                # bop_pdf_max_mb directly, later, isn't safe.
                st.session_state.bop_pdf_max_mb_store = st.session_state.bop_pdf_max_mb
                spacer(6)
                st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                if st.button(pdf_label, key="bop_gen_pdf_btn", use_container_width=True):
                    st.session_state.bop_confirm_step = "pdf_processing"; st.rerun()
                st.markdown('</div>', unsafe_allow_html=True)
                if st.session_state.bop_pdf_status == "error":
                    st.error(f"PDF Error: {st.session_state.bop_run_msg}")
            else:
                for pp in st.session_state.bop_pdf_final_paths:
                    st.success(f"&#10003;  PDF created: {Path(pp).name}")

                # Territory Definitions ("TRDEF") — All Programs, 2.0 only.
                # Left out of the PDF above (82k rows, dominates export time);
                # optional, so it's offered here rather than bundled in.
                if ("All Programs" in st.session_state.bop_built_programs
                        and st.session_state.bop_built_version == "2.0"):
                    spacer(10)
                    if st.session_state.bop_terr_pdf_status == "success":
                        for tp in st.session_state.bop_terr_pdf_paths:
                            st.success(f"&#10003;  Territory Definitions PDF created: {Path(tp).name}")
                    else:
                        st.markdown('<p class="f-hint">Territory Definitions is the last sheet of the All Programs workbook &mdash; its PDF is optional and generated separately since it can take longer.</p>', unsafe_allow_html=True)
                        st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                        if st.button("Generate Territory Definitions PDF (optional)", key="bop_terr_pdf_btn", use_container_width=True):
                            st.session_state.bop_confirm_step = "terr_pdf_processing"; st.rerun()
                        st.markdown('</div>', unsafe_allow_html=True)
                        if st.session_state.bop_terr_pdf_status == "error":
                            st.error(f"Territory Definitions PDF Error: {st.session_state.bop_terr_pdf_msg}")
        elif st.session_state.bop_run_status == "error":
            spacer(10); st.error(st.session_state.bop_run_msg)

        spacer(24)
        st.markdown('<div style="padding-top:14px;border-top:1px solid var(--border);"><p style="font-size:10px;color:#8892A4;letter-spacing:0.8px;text-transform:uppercase;text-align:center;margin:0;line-height:1.9;">Nationwide Insurance &nbsp;&middot;&nbsp; BOP Analytics Division<br>Internal Use Only</p></div>', unsafe_allow_html=True)

    # ── All Programs Consistency Check ──────────────────────────────────────
    # Checks every rating table printed under "All Programs" (see
    # BOP/audit_all_programs_split.py) to confirm — straight from the
    # uploaded ratebooks — whether the factors are really the same across
    # all 7 BOP programs, only differ for Hab, or split further and belong
    # in an individual program section instead. Uses the same ratebook
    # uploads as "Create Rate Pages" above; only NGIC is required.
    spacer(20)
    st.markdown('<div style="padding-top:14px;border-top:1px solid var(--border);"></div>', unsafe_allow_html=True)
    spacer(10)
    st.markdown('<div class="sec-label">&#128269; &nbsp;All Programs Consistency Check</div>', unsafe_allow_html=True)
    st.markdown('<p class="f-hint">Confirms, from the uploaded ratebooks, whether each All Programs rating table really is the same across all 7 BOP programs (Hab, Auto, Food, Retail, Office, Service, Wholesale) &mdash; or whether it splits and belongs somewhere else in the manual.</p>', unsafe_allow_html=True)
    spacer(6)

    audit_ready = _bop_valid("NGIC")
    ac1, _ac2 = st.columns([3, 9])
    run_audit_clicked = False
    with ac1:
        if audit_ready:
            st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
            run_audit_clicked = st.button("Run Consistency Check", key="bop_audit_btn", use_container_width=True)
            st.markdown('</div>', unsafe_allow_html=True)
        else:
            st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
            st.button("Waiting — NGIC ratebook", key="bop_audit_btn_dis", use_container_width=True, disabled=True)
            st.markdown('</div>', unsafe_allow_html=True)

    if run_audit_clicked:
        st.session_state.bop_audit_status = "processing"; st.rerun()

    if st.session_state.bop_audit_status == "processing":
        with st.spinner("Checking every All Programs rating table against the uploaded ratebooks..."):
            from BOP.audit_all_programs_split import load_and_audit, to_excel_bytes
            try:
                def _rb_audit(k):
                    f = st.session_state.get(f"bop_file_{k}")
                    return io.BytesIO(f["bytes"]) if f and "error" not in f else None
                summary_df, detail_df, completeness_df = load_and_audit(
                    ngic=_rb_audit("NGIC"), naco=_rb_audit("NACO"), naff=_rb_audit("NAFF"),
                    nicof=_rb_audit("NICOF"), hicnj=_rb_audit("HICNJ"), cw=_rb_audit("CW"),
                )
                st.session_state.bop_audit_summary = summary_df
                st.session_state.bop_audit_detail = detail_df
                st.session_state.bop_audit_completeness = completeness_df
                st.session_state.bop_audit_report_bytes = to_excel_bytes(summary_df, detail_df, completeness_df)
                st.session_state.bop_audit_status = "success"
            except Exception as e:
                import traceback; traceback.print_exc()
                st.session_state.bop_audit_status = "error"; st.session_state.bop_audit_msg = str(e)
        st.rerun()

    if st.session_state.bop_audit_status == "success" and st.session_state.bop_audit_summary is not None:
        summary_df = st.session_state.bop_audit_summary
        spacer(10)

        FINDING_COLORS = {
            "SINGLE":               "#E6F4EA",
            "HAB_SPLIT":            "#E6F0FA",
            "SPLIT_NOT_HAB":        "#FFF4E0",
            "MULTI_SPLIT":          "#FCE4E4",
            "NO_PROGRAM_DIMENSION": "#F1F1F1",
            "TABLE_NOT_FOUND":      "#F1F1F1",
        }

        def _row_style(row):
            color = FINDING_COLORS.get(row["Finding"], "")
            return [f"background-color: {color}"] * len(row)

        counts = summary_df["Finding"].value_counts().to_dict()
        def _badge(label, n, color):
            return f'<span style="background:{color};border-radius:4px;padding:2px 8px;margin-right:6px;font-size:12px;">{label}: {n}</span>'
        st.markdown(
            _badge("Single", counts.get("SINGLE", 0), FINDING_COLORS["SINGLE"])
            + _badge("Hab split", counts.get("HAB_SPLIT", 0), FINDING_COLORS["HAB_SPLIT"])
            + _badge("Split, not Hab", counts.get("SPLIT_NOT_HAB", 0), FINDING_COLORS["SPLIT_NOT_HAB"])
            + _badge("3+ way split", counts.get("MULTI_SPLIT", 0), FINDING_COLORS["MULTI_SPLIT"])
            + _badge("No program data / not found",
                     counts.get("NO_PROGRAM_DIMENSION", 0) + counts.get("TABLE_NOT_FOUND", 0),
                     FINDING_COLORS["NO_PROGRAM_DIMENSION"]),
            unsafe_allow_html=True,
        )
        spacer(6)

        st.dataframe(summary_df.style.apply(_row_style, axis=1), use_container_width=True, hide_index=True)

        needs_review = summary_df[summary_df["Finding"].isin(["SPLIT_NOT_HAB", "MULTI_SPLIT"])]
        if not needs_review.empty:
            detail_df = st.session_state.bop_audit_detail
            with st.expander(f"⚠ {len(needs_review)} table(s) need a closer look — program groupings"):
                st.dataframe(detail_df[detail_df["Table"].isin(needs_review["Table"])], use_container_width=True, hide_index=True)

        completeness_df = st.session_state.get("bop_audit_completeness")
        if completeness_df is not None and not completeness_df.empty:
            missing_df = completeness_df[completeness_df["Flag"] == "MISSING"]
            spacer(10)
            st.markdown('<div class="sec-label">Class Code Completeness &mdash; every Peril TypeCode (except allperil) checked against all 7 program bands</div>', unsafe_allow_html=True)
            if missing_df.empty:
                st.success("Every Peril TypeCode has a row for all 7 programs (Hab, Auto, Food, Retail, Office, Service, Wholesale) in every table checked.")
            else:
                st.error(f"{len(missing_df)} (table, Peril TypeCode) pair(s) are missing at least one program's Class_Code_Min band:")
                st.dataframe(
                    missing_df.style.apply(lambda row: ["background-color: #FCE4E4"] * len(row), axis=1),
                    use_container_width=True, hide_index=True,
                )

        spacer(8)
        st.download_button(
            "Download Full Report (.xlsx)",
            data=st.session_state.bop_audit_report_bytes,
            file_name="BOP All Programs Split Audit.xlsx",
            key="bop_audit_download_btn",
        )
    elif st.session_state.bop_audit_status == "error":
        spacer(10); st.error(f"Consistency check failed: {st.session_state.bop_audit_msg}")


# ─── COMMERCIAL PROPERTY ──────────────────────────────────────────────────────
elif active_lob == "Commercial Property":

    from CP.CPRates import MarketOptions

    cp_opts = st.session_state.cp_opts
    cp_files = st.session_state.cp_files

    # ── Mode toggle ───────────────────────────────────────────────────────────
    # Mirrors BOP's "Individual Company" / "Small Market" toggle. Individual:
    # lower-level companies (NACO / NAFF / NICOF) -> NGIC -> CW. Small Market:
    # Small Market / Middle Market -> Applies to All (state) -> CW.
    cp_mode = st.session_state.cp_mode
    cm1, cm2, cm3, _ = st.columns([2, 2, 2, 6])
    for col, mode_key, label in ((cm1, "individual", "Individual Company"), (cm2, "small_market", "Small Market"), (cm3, "hex", "Hex Validation")):
        with col:
            if st.button(label, key=f"cp_btn_{mode_key}", use_container_width=True,
                         type="primary" if cp_mode == mode_key else "secondary"):
                if cp_mode != mode_key:
                    st.session_state.cp_mode = mode_key
                    st.session_state.cp_confirm_step = "idle"; st.rerun()
    spacer(16)

    def cp_file_chip(val):
        """Persistent "file name" line under a single-file uploader. Streamlit
        drops an uploader's own file chip whenever it isn't rendered for a run
        (mode switch, option toggle), even though the file is still kept in
        session_state — so echo the kept name, the way the ratebook table does."""
        if val and "name" in val:
            st.markdown(f'<div style="font-size:12px;color:#1a7f37;margin:-4px 0 2px 2px;">&#10003;&nbsp; {val["name"]}</div>',
                        unsafe_allow_html=True)

    def cp_save_location(widget_key):
        """Save-location widget shared by both modes (one cp_save_dir)."""
        st.markdown('<p class="f-label">&#128193; &nbsp;Save Location</p>', unsafe_allow_html=True)
        typed = st.text_input(f"cp_save_path_{widget_key}", value=st.session_state.cp_save_dir,
                              placeholder="Paste path or click Browse", label_visibility="collapsed")
        if typed != st.session_state.cp_save_dir: st.session_state.cp_save_dir = typed
        if st.button("Browse", key=f"cp_browse_{widget_key}"):
            folder = browse_folder()
            if folder: st.session_state.cp_save_dir = folder; st.rerun()
        if st.session_state.cp_save_dir:
            p = st.session_state.cp_save_dir
            st.markdown(f'<p class="f-ok">&#10003; &nbsp;{("…"+p[-38:]) if len(p)>40 else p}</p>', unsafe_allow_html=True)
        else:
            st.markdown('<p class="f-hint">Browse your device or paste the full folder path</p>', unsafe_allow_html=True)

    def cp_rdy(ok, title, sub):
        d = "dot-ok" if ok else "dot-wait"; i = "&#10003;" if ok else "&#9675;"
        return f'<div class="rdy-row"><div class="rdy-dot {d}">{i}</div><div><div class="rdy-title">{title}</div><div class="rdy-sub">{sub}</div></div></div>'

    # ══════════════════════════════════════════════════════════════════════════
    # RATE PAGES MODE
    # ══════════════════════════════════════════════════════════════════════════
    if cp_mode in ("individual", "small_market"):
        cp_is_sm = cp_mode == "small_market"

        # ── Market contents ───────────────────────────────────────────────────
        st.markdown('<div class="sec-label">&#128209; &nbsp;Markets &amp; Contents</div>', unsafe_allow_html=True)

        def cp_check(label, name, disabled=False, help=None):
            cp_opts[name] = st.checkbox(label, key=f"cp_w_{name}", value=cp_opts[name],
                                        disabled=disabled, help=help)
            return cp_opts[name]

        mkt_cols = st.columns(2, gap="large")
        for col, tag, title in ((mkt_cols[0], "sm", "Small Market"), (mkt_cols[1], "mm", "Middle Market")):
            with col, st.container(border=True):
                on = cp_check(f"Build {title} rate pages", f"{tag}_enabled")
                a, b = st.columns(2)
                with a:
                    cp_check("Loss Cost Multiplier + Crime", f"{tag}_lcm", disabled=not on,
                             help="LCM and Crime Endorsement pages")
                    cp_check("Territory Adjustment", f"{tag}_territory", disabled=not on,
                             help="Needs the Hex ratebook")
                    cp_check("Deductible", f"{tag}_deductible", disabled=not on)
                    if tag == "mm":
                        cp_check("Segmentation Removal", "mm_segmentation_removal", disabled=not on,
                                 help="Adds the Tiering / LEAF / Age of Building pages; changes the Full Rate Manual AOI pages")
                with b:
                    cp_check("Package Modification Factor", f"{tag}_pmf", disabled=not on)
                    cp_check("Capping Range", f"{tag}_capping", disabled=not on)
                    cp_check("Full Rate Manual", f"{tag}_full_manual", disabled=not on)
                if on and cp_opts[f"{tag}_capping"]:
                    n1, n2 = st.columns(2)
                    with n1:
                        cp_opts[f"{tag}_cap_min"] = st.number_input(
                            "Min cap (decimal, e.g. -0.5)", key=f"cp_w_{tag}_cap_min", value=float(cp_opts[f"{tag}_cap_min"]),
                            min_value=-1.0, max_value=10.0, step=0.05, format="%.3f")
                    with n2:
                        cp_opts[f"{tag}_cap_max"] = st.number_input(
                            "Max cap (decimal, e.g. 0.5)", key=f"cp_w_{tag}_cap_max", value=float(cp_opts[f"{tag}_cap_max"]),
                            min_value=-1.0, max_value=10.0, step=0.05, format="%.3f")
        spacer(16)

        L, R = st.columns([13, 7], gap="large")

        # ── Ratebook upload & assignment ──────────────────────────────────────
        CP_IND_KEYS = ["NGIC", "NACO", "NAFF", "NICOF", "MM", "CW"]
        CP_SM_LABELS = {"SM": "Small Market", "MM": "Middle Market", "ATA": "Applies to All / State", "CW": "Countrywide"}
        ind_slots = [(k, rx) for k, _, rx in CP_SLOTS if k in CP_IND_KEYS]
        cp_terr = st.session_state.cp_terr_files
        sm_on, mm_on = cp_opts["sm_enabled"], cp_opts["mm_enabled"]
        hex_needed = (sm_on and cp_opts["sm_territory"]) or (mm_on and cp_opts["mm_territory"])

        with L:
            st.markdown('<div class="sec-label">&#128194; &nbsp;Proposed Ratebooks</div>', unsafe_allow_html=True)
            if not cp_is_sm:
                st.markdown('<p class="f-hint">Lookup hierarchy: <b>NACO / NAFF / NICOF</b> &rarr; <b>NGIC</b> &rarr; <b>Countrywide</b>. Middle Market pages use the MM ratebook.</p>', unsafe_allow_html=True)
                uploaded = st.file_uploader(
                    "Select all ratebook files at once — filenames must contain the company code (NGIC, NACO, NAFF, NICOF, MM, CW)",
                    type=["xlsx", "xlsm", "xls"], accept_multiple_files=True,
                    key=f"cp_multi_up_{st.session_state.cp_upload_reset}",
                )
                # Filename detection (first match wins); files nothing matches are assigned by hand.
                unmatched = []
                if uploaded:
                    grouped = {}
                    for f in uploaded:
                        slot = st.session_state.cp_manual_assign.get(f.name) or next(
                            (k for k, rx in ind_slots if re.search(rx, f.name.upper())), None)
                        if slot is None:
                            unmatched.append(f)
                        else:
                            grouped.setdefault(slot, []).append(f)
                    new_files = {}
                    for slot, files in grouped.items():
                        if len(files) == 1:
                            new_files[slot] = {"name": files[0].name, "bytes": files[0].getvalue()}
                        else:
                            new_files[slot] = {"error": "multiple", "names": [f.name for f in files]}
                    st.session_state.cp_files = cp_files = new_files
                if unmatched:
                    st.markdown('<p class="f-hint">&#9888; These files did not match a ratebook name — pick where each belongs:</p>', unsafe_allow_html=True)
                    for f in unmatched:
                        uc1, uc2 = st.columns([3, 2])
                        with uc1:
                            st.markdown(f'<div style="font-size:12px;padding-top:8px;">{f.name}</div>', unsafe_allow_html=True)
                        with uc2:
                            pick = st.selectbox(f"Assign {f.name}", ["— choose —"] + CP_IND_KEYS, key=f"cp_assign_{f.name}",
                                                label_visibility="collapsed")
                        if pick != "— choose —":
                            st.session_state.cp_manual_assign[f.name] = pick; st.rerun()
                active_keys = CP_IND_KEYS
                labels = {k: CP_SLOT_LABELS[k] for k in CP_IND_KEYS}
                cp_active = cp_files
                required = {"NGIC": sm_on, "MM": mm_on}
            else:
                st.markdown('<p class="f-hint">Lookup hierarchy: <b>Small Market / Middle Market</b> &rarr; <b>Applies to All (State)</b> &rarr; <b>Countrywide</b>.</p>', unsafe_allow_html=True)
                for slot, label in (("SM", "Select the Small Market ratebook"), ("MM", "Select the Middle Market ratebook"),
                                    ("ATA", "Select the Applies to All / State ratebook"), ("CW", "Select the Countrywide ratebook (optional)")):
                    up = st.file_uploader(label, type=["xlsx", "xlsm", "xls"], accept_multiple_files=False,
                                          key=f"cp_sm_up_{slot}_{st.session_state.cp_sm_reset}")
                    if up:
                        st.session_state.cp_sm_files[slot] = {"name": up.name, "bytes": up.getvalue()}
                    cp_file_chip(st.session_state.cp_sm_files.get(slot))
                    spacer(2)
                active_keys = ["SM", "MM", "ATA", "CW"]
                labels = CP_SM_LABELS
                cp_active = st.session_state.cp_sm_files
                required = {"SM": sm_on, "MM": mm_on, "ATA": True}

            # ── Territory files (both modes) ──────────────────────────────────
            spacer(6)
            st.markdown('<div class="sec-label">&#128506; &nbsp;Territory Files</div>', unsafe_allow_html=True)
            for slot, label in (("HEX", "Select the Hex / Territory ratebook" + (" (needed for Territory Adjustment)" if hex_needed else " (optional)")),):
                up = st.file_uploader(label, type=["xlsx", "xlsm", "xls"], accept_multiple_files=False,
                                      key=f"cp_terr_up_{slot}_{st.session_state.cp_terr_reset}")
                if up:
                    cp_terr[slot] = {"name": up.name, "bytes": up.getvalue()}
                cp_file_chip(cp_terr.get(slot))
                spacer(2)

            # ── Assignment table ──────────────────────────────────────────────
            rows_html = ""; n_ok = n_err = 0
            table = [(k, labels[k], cp_active.get(k), required.get(k, False)) for k in active_keys] + \
                    [("HEX", "Hex / Territory", cp_terr.get("HEX"), bool(hex_needed))]
            for key, label, val, req in table:
                bh = '<span class="ab-req">Required</span>' if req else '<span class="ab-opt">Optional</span>'
                if val is None:
                    rows_html += f'<div class="arow arow-empty"><span class="aco">{label} {bh}</span><span class="afile">Not uploaded</span><span class="astat astat-empty">—</span></div>'
                elif "error" in val:
                    n_err += 1
                    rows_html += f'<div class="arow arow-error"><span class="aco">{label} {bh}</span><span class="afile afile-err">&#9888;&nbsp; Multiple files: {", ".join(val["names"])}</span><span class="astat astat-err">&#10005;</span></div>'
                else:
                    n_ok += 1
                    rows_html += f'<div class="arow arow-ok"><span class="aco">{label} {bh}</span><span class="afile afile-assigned">{val["name"]}</span><span class="astat astat-ok">&#10003;</span></div>'
            summary = f'{n_ok} assigned' + (f' &nbsp;&middot;&nbsp; <span style="color:#C8102E;font-weight:700;">{n_err} conflict{"s" if n_err>1 else ""}</span>' if n_err else '')
            st.markdown(f'<div class="assign-wrap"><div class="assign-hdr"><span>File Assignment</span><span>{summary}</span></div>{rows_html}</div>', unsafe_allow_html=True)
            st.markdown('<p class="f-hint">Without a Countrywide upload, the official CW ratebook for the state is picked automatically (VT/KY, UT/MI/DE/TN/AL, NY and all other states each have their own).</p>', unsafe_allow_html=True)

            if cp_active or cp_terr or st.session_state.cp_manual_assign:
                spacer(8)
                _, clr = st.columns([5, 1])
                with clr:
                    if st.button("Clear all", type="secondary", key="cp_clear_btn"):
                        if cp_is_sm:
                            st.session_state.cp_sm_files = {}; st.session_state.cp_sm_reset += 1
                        else:
                            st.session_state.cp_files = {}; st.session_state.cp_manual_assign = {}
                            st.session_state.cp_upload_reset += 1
                        st.session_state.cp_terr_files = {}; st.session_state.cp_terr_reset += 1
                        st.session_state.cp_run_status = "idle"
                        st.rerun()

        # ── Configuration / readiness / run ───────────────────────────────────
        with R:
            st.markdown('<div class="sec-label">&#9881; &nbsp;Configuration</div>', unsafe_allow_html=True)
            cp_save_location("pages")
            spacer(6)

            cp_all = {**cp_active, **cp_terr}

            def cp_valid(k):
                v = cp_all.get(k)
                return v is not None and "error" not in v

            # Small Market mode: SM / MM need the Applies to All (state) ratebook behind them.
            has_base = (cp_valid("SM") and cp_valid("ATA")) if cp_is_sm else cp_valid("NGIC")
            n_markets = int(sm_on) + int(mm_on)
            save_ok = bool(st.session_state.cp_save_dir)
            conflicts = [labels.get(k, k) for k, v in cp_all.items() if "error" in v]
            bad_caps = [t.upper() for t in ("sm", "mm")
                        if cp_opts[f"{t}_enabled"] and cp_opts[f"{t}_capping"]
                        and not cp_opts[f"{t}_cap_min"] < cp_opts[f"{t}_cap_max"]]

            # (ok, title, subtitle, blocker text) — rows only for what the chosen markets need
            checks = [(n_markets > 0, f'Market(s) Selected &nbsp;<span style="font-size:10px;color:#6B7A9E;font-weight:400;">{n_markets}/2</span>',
                       ", ".join(n for n, on in (("Small Market", sm_on), ("Middle Market", mm_on)) if on) or "Not yet selected",
                       "market selection")]
            if sm_on:
                need = "Small Market + Applies to All" if cp_is_sm else "NGIC"
                checks.append((has_base, "Small Market ratebooks", "Uploaded" if has_base else f"Upload {need}", f"{need} ratebook"))
            if mm_on:
                mm_ok = cp_valid("MM") and (cp_valid("ATA") if cp_is_sm else True)
                need = "Middle Market + Applies to All" if cp_is_sm else "MM"
                checks.append((mm_ok, "Middle Market ratebooks", "Uploaded" if mm_ok else f"Upload {need}", f"{need} ratebook"))
            if hex_needed:
                checks.append((cp_valid("HEX"), "Hex ratebook", "Uploaded" if cp_valid("HEX") else "Required for Territory Adjustment", "Hex ratebook"))
            if bad_caps:
                checks.append((False, "Capping range", f"{' / '.join(bad_caps)}: min must be below max", "capping range"))
            if conflicts:
                checks.append((False, "File conflicts", f"Multiple files for: {', '.join(conflicts)}", "file conflicts"))
            sdv = st.session_state.cp_save_dir
            checks.append((save_ok, "Save location", (("…"+sdv[-36:]) if len(sdv)>38 else sdv) if save_ok else "Not yet selected", "save location"))

            st.markdown('<div class="sec-label">&#128203; &nbsp;Readiness</div>', unsafe_allow_html=True)
            st.markdown('<div class="rdy-card">' + "".join(cp_rdy(ok, t, s) for ok, t, s, _ in checks) + '</div>', unsafe_allow_html=True)
            blockers = [b for ok, _, _, b in checks if not ok]
            ready = not blockers

            def cp_market_options(tag):
                return MarketOptions(
                    enabled=cp_opts[f"{tag}_enabled"], lcm=cp_opts[f"{tag}_lcm"], pmf=cp_opts[f"{tag}_pmf"],
                    territory=cp_opts[f"{tag}_territory"], capping=cp_opts[f"{tag}_capping"],
                    cap_min=cp_opts[f"{tag}_cap_min"], cap_max=cp_opts[f"{tag}_cap_max"],
                    deductible=cp_opts[f"{tag}_deductible"], full_manual=cp_opts[f"{tag}_full_manual"],
                    segmentation_removal=cp_opts.get(f"{tag}_segmentation_removal", False))

            step = st.session_state.cp_confirm_step
            if step == "idle":
                if ready:
                    st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                    if st.button("Create Rate Pages", key="cp_run_btn", use_container_width=True):
                        st.session_state.cp_confirm_step = "confirm"; st.session_state.cp_run_status = "idle"; st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)
                else:
                    st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                    st.button(f"Waiting — {', '.join(blockers)}", key="cp_run_btn_dis", use_container_width=True, disabled=True)
                    st.markdown('</div>', unsafe_allow_html=True)

            elif step == "confirm":
                st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                st.button("Create Rate Pages", key="cp_run_btn_cfm", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                st.markdown('<div class="warn-box"><div class="wb-head"><span class="wb-icon">⚠️</span><span class="wb-title">Close &amp; save all open Excel files</span></div><p class="wb-body">The builder needs exclusive access to the workbooks. Please save and close any open <code>.xlsx</code> / <code>.xlsm</code> files before proceeding.</p></div>', unsafe_allow_html=True)
                spacer(8)
                bc1, bc2 = st.columns(2)
                with bc1:
                    if st.button("Cancel", key="cp_cancel_btn", use_container_width=True, type="secondary"):
                        st.session_state.cp_confirm_step = "idle"; st.rerun()
                with bc2:
                    if st.button("Proceed", key="cp_proceed_btn", use_container_width=True, type="primary"):
                        st.session_state.cp_confirm_step = "processing"; st.rerun()

            elif step == "processing":
                st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                st.button("Processing Excel...", key="cp_run_btn_proc", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                loader_ph = st.empty()
                def cp_progress(msg):
                    loader_ph.markdown(f'<div class="inline-loader"><div class="spin-ring"></div><div><div class="loader-label">Creating Excel rate pages…</div><div class="loader-sub">{msg}</div></div></div>', unsafe_allow_html=True)
                cp_progress("Please wait while the workbooks are processed.")
                from CP.CPRatePages import run as run_cp_rate_pages
                try:
                    def _cpb(k):
                        f = cp_all.get(k)
                        return f["bytes"] if f and "error" not in f else None
                    st.session_state.cp_results = run_cp_rate_pages(
                        folder_selected=st.session_state.cp_save_dir,
                        small_market=cp_market_options("sm"), middle_market=cp_market_options("mm"),
                        NGICRatebook=_cpb("NGIC"), NACORatebook=_cpb("NACO"), NAFFRatebook=_cpb("NAFF"),
                        NICOFRatebook=_cpb("NICOF"), MMRatebook=_cpb("MM"), SMRatebook=_cpb("SM"),
                        ATARatebook=_cpb("ATA"), HexRatebook=_cpb("HEX"), CWRatebook=_cpb("CW"),
                        progress_callback=cp_progress)
                    st.session_state.cp_run_status = "success"; st.session_state.cp_pdf_status = "idle"
                except Exception as e:
                    import traceback; traceback.print_exc()
                    st.session_state.cp_run_status = "error"; st.session_state.cp_run_msg = str(e)
                st.session_state.cp_confirm_step = "idle"; st.rerun()

            elif step == "pdf_processing":
                st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                st.button("Generating PDF...", key="cp_pdf_btn_proc", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                loader_ph2 = st.empty()
                def cp_pdf_progress(msg):
                    loader_ph2.markdown(f'<div class="inline-loader"><div class="spin-ring"></div><div><div class="loader-label">Converting to PDF…</div><div class="loader-sub">{msg}</div></div></div>', unsafe_allow_html=True)
                from CP.CPRatePages import generate_pdf_only as cp_generate_pdf_only
                try:
                    for res in st.session_state.cp_results:
                        cp_pdf_progress(f"{Path(res['xlsx']).name}")
                        cp_generate_pdf_only(res["xlsx"], res["pdf"], progress_callback=cp_pdf_progress)
                    st.session_state.cp_pdf_status = "success"
                except Exception as e:
                    import traceback; traceback.print_exc()
                    st.session_state.cp_pdf_status = "error"; st.session_state.cp_run_msg = str(e)
                st.session_state.cp_confirm_step = "idle"; st.rerun()

            if st.session_state.cp_run_status == "success":
                spacer(10)
                for res in st.session_state.cp_results:
                    st.success(f"&#10003;  Excel created: {Path(res['xlsx']).name}")
                if st.session_state.cp_pdf_status != "success":
                    st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                    if st.button("Generate PDF Document" + ("s" if len(st.session_state.cp_results) > 1 else ""),
                                 key="cp_gen_pdf_btn", use_container_width=True):
                        st.session_state.cp_confirm_step = "pdf_processing"; st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)
                    if st.session_state.cp_pdf_status == "error":
                        st.error(f"PDF Error: {st.session_state.cp_run_msg}")
                else:
                    for res in st.session_state.cp_results:
                        st.success(f"&#10003;  PDF created: {Path(res['pdf']).name}")
            elif st.session_state.cp_run_status == "error":
                spacer(10); st.error(st.session_state.cp_run_msg)

            spacer(24)
            st.markdown('<div style="padding-top:14px;border-top:1px solid var(--border);"><p style="font-size:10px;color:#8892A4;letter-spacing:0.8px;text-transform:uppercase;text-align:center;margin:0;line-height:1.9;">Nationwide Insurance &nbsp;&middot;&nbsp; CP Analytics Division<br>Internal Use Only</p></div>', unsafe_allow_html=True)

    # ══════════════════════════════════════════════════════════════════════════
    # HEX VALIDATION MODE
    # ══════════════════════════════════════════════════════════════════════════
    else:
        hex_files = st.session_state.cp_hex_files
        L, R = st.columns([13, 7], gap="large")

        with L:
            st.markdown('<div class="sec-label">&#128194; &nbsp;Files to Compare</div>', unsafe_allow_html=True)
            st.markdown('<p class="f-hint">Compares the Territory sheet factors (BGI / BGII / SCOL) of the rate pages against the Hexbook. '
                        'Upload the Hexbook and at least one of the SM / MM Excel rate page files.</p>', unsafe_allow_html=True)
            spacer(4)
            for slot, label in (("HEX", "Select the Hexbook"), ("SM", "Select the SM Excel rate page file"), ("MM", "Select the MM Excel rate page file")):
                up = st.file_uploader(label, type=["xlsx", "xlsm", "xls"], accept_multiple_files=False,
                                      key=f"cp_hex_up_{slot}_{st.session_state.cp_hex_reset}")
                if up:
                    hex_files[slot] = {"name": up.name, "bytes": up.getvalue()}
                cp_file_chip(hex_files.get(slot))
                spacer(4)

            rows_html = ""; n_ok = 0
            for slot, label, req in (("HEX", "Hexbook", True), ("SM", "SM Rate Pages", False), ("MM", "MM Rate Pages", False)):
                val = hex_files.get(slot)
                bh = '<span class="ab-req">Required</span>' if req else '<span class="ab-opt">One of SM / MM</span>'
                if val is None:
                    rows_html += f'<div class="arow arow-empty"><span class="aco">{label} {bh}</span><span class="afile">Not uploaded</span><span class="astat astat-empty">—</span></div>'
                else:
                    n_ok += 1
                    rows_html += f'<div class="arow arow-ok"><span class="aco">{label} {bh}</span><span class="afile afile-assigned">{val["name"]}</span><span class="astat astat-ok">&#10003;</span></div>'
            st.markdown(f'<div class="assign-wrap"><div class="assign-hdr"><span>File Assignment</span><span>{n_ok} assigned</span></div>{rows_html}</div>', unsafe_allow_html=True)

            if hex_files:
                spacer(8)
                _, clr = st.columns([5, 1])
                with clr:
                    if st.button("Clear all", type="secondary", key="cp_hex_clear_btn"):
                        st.session_state.cp_hex_files = {}
                        st.session_state.cp_hex_reset += 1
                        st.session_state.cp_hex_status = "idle"
                        st.rerun()

        with R:
            st.markdown('<div class="sec-label">&#9881; &nbsp;Configuration</div>', unsafe_allow_html=True)
            cp_save_location("hex")
            spacer(6)
            hex_ok = "HEX" in hex_files and ("SM" in hex_files or "MM" in hex_files)
            save_ok = bool(st.session_state.cp_save_dir)
            sdv = st.session_state.cp_save_dir
            st.markdown('<div class="sec-label">&#128203; &nbsp;Readiness</div>', unsafe_allow_html=True)
            st.markdown('<div class="rdy-card">'
                + cp_rdy("HEX" in hex_files, "Hexbook", "Uploaded" if "HEX" in hex_files else "Required")
                + cp_rdy("SM" in hex_files or "MM" in hex_files, "SM and/or MM rate pages", "Uploaded" if ("SM" in hex_files or "MM" in hex_files) else "Upload at least one")
                + cp_rdy(save_ok, "Save location", (("…"+sdv[-36:]) if len(sdv)>38 else sdv) if save_ok else "Not yet selected")
                + '</div>', unsafe_allow_html=True)

            if hex_ok and save_ok:
                st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                run_hex = st.button("Create Validation File", key="cp_hex_run_btn", use_container_width=True)
                st.markdown('</div>', unsafe_allow_html=True)
                if run_hex:
                    from CP.CPHexValidate import validate as cp_validate_hex
                    try:
                        with st.spinner("Comparing factors…"):
                            st.session_state.cp_hex_result = cp_validate_hex(
                                hex_files["HEX"]["bytes"],
                                sm_pages=hex_files["SM"]["bytes"] if "SM" in hex_files else None,
                                mm_pages=hex_files["MM"]["bytes"] if "MM" in hex_files else None,
                                folder=st.session_state.cp_save_dir)
                        st.session_state.cp_hex_status = "success"
                    except Exception as e:
                        import traceback; traceback.print_exc()
                        st.session_state.cp_hex_status = "error"; st.session_state.cp_hex_msg = str(e)
                    st.rerun()
            else:
                missing = (["Hexbook"] if "HEX" not in hex_files else []) \
                        + (["SM / MM rate pages"] if not ("SM" in hex_files or "MM" in hex_files) else []) \
                        + (["save location"] if not save_ok else [])
                st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                st.button(f"Waiting — {', '.join(missing)}", key="cp_hex_run_btn_dis", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)

            if st.session_state.cp_hex_status == "success" and st.session_state.cp_hex_result:
                res = st.session_state.cp_hex_result
                spacer(10)
                st.success(f"&#10003;  Validation file created: {Path(res['path']).name}")
                rows_html = ""
                for sheet, n_diff in res["counts"].items():
                    if n_diff == 0:
                        rows_html += f'<div class="arow arow-ok"><span class="aco">{sheet}</span><span class="afile afile-assigned">No differences</span><span class="astat astat-ok">&#10003;</span></div>'
                    else:
                        rows_html += f'<div class="arow arow-error"><span class="aco">{sheet}</span><span class="afile afile-err">{n_diff:,} territor{"y" if n_diff == 1 else "ies"} differ</span><span class="astat astat-err">&#9888;</span></div>'
                st.markdown(f'<div class="assign-wrap"><div class="assign-hdr"><span>{res["state"]} &middot; Result</span><span>{len(res["counts"])} comparison{"s" if len(res["counts"]) > 1 else ""}</span></div>{rows_html}</div>', unsafe_allow_html=True)
                spacer(8)
                st.download_button("Download validation file (.xlsx)", data=res["bytes"],
                                   file_name=Path(res["path"]).name, key="cp_hex_download_btn", use_container_width=True)
            elif st.session_state.cp_hex_status == "error":
                spacer(10); st.error(st.session_state.cp_hex_msg)


# ─── FARM COMMERCIAL PROPERTY (Farm CP) ───────────────────────────────────────
# One upload (the NWAG ratebook). The rate pages, and what each one shows, come
# from FCP/FCP Input File.xlsx; the engine is FCP/FCPRates.py (see FCP/FCPRatePages.py).
elif active_lob == "Farm Commercial Property":

    import html as _html
    from FCP.fcp_config import load_fcp_config
    from FCP.FCPRatePages import inspect_ratebook as fcp_inspect, inspect_cw_ratebook as fcp_inspect_cw
    from FCP.FCPRates import missing_sheets as fcp_missing_sheets

    def fcp_rdy(ok, title, sub):
        d = "dot-ok" if ok else "dot-wait"; i = "&#10003;" if ok else "&#9675;"
        return f'<div class="rdy-row"><div class="rdy-dot {d}">{i}</div><div><div class="rdy-title">{title}</div><div class="rdy-sub">{sub}</div></div></div>'

    try:
        fcp_cfg, fcp_cfg_err = load_fcp_config(), ""
    except Exception as e:                      # a mistake in the Input File: say what and where
        fcp_cfg, fcp_cfg_err = None, str(e)

    if fcp_cfg is None:
        st.markdown(f'<div class="warn-box"><div class="wb-head"><span class="wb-icon">⚠️</span><span class="wb-title">'
                    f'The FCP Input File needs fixing</span></div><p class="wb-body">{_html.escape(fcp_cfg_err)}</p>'
                    f'<p class="wb-body">Fix it in <code>FCP/FCP Input File.xlsx</code>, save, and this page reloads it.</p></div>',
                    unsafe_allow_html=True)
        if st.button("Check the Input File again", key="fcp_cfg_retry"):
            st.rerun()
    else:
        fcp_file = st.session_state.fcp_file
        fcp_cw = st.session_state.fcp_cw_file
        # Coming from another page: Streamlit has emptied the uploader, so forget its last state.
        if not st.session_state.get("_fcp_on_page"):
            st.session_state._fcp_up_had_file = False
            st.session_state._fcp_cw_up_had_file = False
        st.session_state._fcp_on_page = True

        # Every page in the FCP Input File's Rate Pages tab is built; there is nothing to choose.
        chosen = list(fcp_cfg.pages)

        L, R = st.columns([13, 7], gap="large")

        # ── Ratebook upload ───────────────────────────────────────────────────
        with L:
            st.markdown('<div class="sec-label">&#128194; &nbsp;Proposed Ratebook</div>', unsafe_allow_html=True)
            st.markdown('<p class="f-hint">The <b>NWAG</b> (Nationwide Agribusiness) Farm Commercial Property '
                        'ratebook is required; the state and effective date are read from it. The <b>Countrywide</b> '
                        'ratebook is optional: a table NWAG does not have is read from it.</p>',
                        unsafe_allow_html=True)
            up = st.file_uploader("Select the NWAG ratebook", type=["xlsx", "xlsm", "xls"], accept_multiple_files=False,
                                  key=f"fcp_up_{st.session_state.fcp_upload_reset}")
            if up is not None and (fcp_file is None or fcp_file.get("id") != up.file_id):
                with st.spinner("Reading the ratebook…"):
                    data = up.getvalue()
                    fcp_file = {"name": up.name, "bytes": data, "id": up.file_id, "info": fcp_inspect(data)}
                st.session_state.fcp_file = fcp_file
                st.session_state.fcp_run_status = "idle"
            elif up is None and st.session_state.get("_fcp_up_had_file") and fcp_file:
                # The uploader showed the file last run and is empty now: its ✕ was clicked.
                st.session_state.fcp_file = fcp_file = None
                st.session_state.fcp_run_status = "idle"
            st.session_state._fcp_up_had_file = up is not None
            if fcp_file:       # the uploader forgets its file when the page is left; this line does not
                st.markdown(f'<div style="font-size:12px;color:#1a7f37;margin:-4px 0 2px 2px;">&#10003;&nbsp; '
                            f'{_html.escape(fcp_file["name"])}</div>', unsafe_allow_html=True)

            cw_up = st.file_uploader("Select the Countrywide ratebook (optional)", type=["xlsx", "xlsm", "xls"],
                                     accept_multiple_files=False, key=f"fcp_cw_up_{st.session_state.fcp_upload_reset}")
            if cw_up is not None and (fcp_cw is None or fcp_cw.get("id") != cw_up.file_id):
                with st.spinner("Reading the Countrywide ratebook…"):
                    data = cw_up.getvalue()
                    fcp_cw = {"name": cw_up.name, "bytes": data, "id": cw_up.file_id, "info": fcp_inspect_cw(data)}
                st.session_state.fcp_cw_file = fcp_cw
                st.session_state.fcp_run_status = "idle"
            elif cw_up is None and st.session_state.get("_fcp_cw_up_had_file") and fcp_cw:
                st.session_state.fcp_cw_file = fcp_cw = None
                st.session_state.fcp_run_status = "idle"
            st.session_state._fcp_cw_up_had_file = cw_up is not None
            if fcp_cw:
                st.markdown(f'<div style="font-size:12px;color:#1a7f37;margin:-4px 0 2px 2px;">&#10003;&nbsp; '
                            f'{_html.escape(fcp_cw["name"])}</div>', unsafe_allow_html=True)

            # What was found in it, and what is missing for the chosen pages
            info = fcp_file["info"] if fcp_file else None
            # (page tab, sheet) pairs: a page may read several sheets (IRPM: one per line)
            cw_error = fcp_cw["info"]["error"] if fcp_cw else ""
            cw_sheets = fcp_cw["info"]["sheets"] if fcp_cw else []
            missing = (fcp_missing_sheets(info["sheets"] + cw_sheets, chosen)
                       if info and not info["error"] else [])
            if fcp_file is None:
                row = ('arow-empty', 'Not uploaded', 'astat-empty', '—', 'afile')
            elif info["error"]:
                row = ('arow-error', f'&#9888;&nbsp; {_html.escape(fcp_file["name"])} — {_html.escape(info["error"])}',
                       'astat-err', '&#10005;', 'afile afile-err')
            elif missing:
                row = ('arow-error', f'&#9888;&nbsp; {_html.escape(fcp_file["name"])}'
                                     f'{" and the Countrywide ratebook have" if fcp_cw else " —"} no ' + ", no ".join(
                           f"'{_html.escape(s)}' sheet (for {_html.escape(t)})" for t, s in missing),
                       'astat-err', '&#10005;', 'afile afile-err')
            else:
                row = ('arow-ok', f'{_html.escape(fcp_file["name"])} &nbsp;&middot;&nbsp; {_html.escape(info["state"])} '
                                  f'&middot; effective {info["effective"]}', 'astat-ok', '&#10003;', 'afile afile-assigned')
            if fcp_cw is None:
                cw_row = ('arow-empty', 'Not uploaded', 'astat-empty', '—', 'afile')
            elif cw_error:
                cw_row = ('arow-error', f'&#9888;&nbsp; {_html.escape(fcp_cw["name"])} — {_html.escape(cw_error)}',
                          'astat-err', '&#10005;', 'afile afile-err')
            else:
                cw_row = ('arow-ok', _html.escape(fcp_cw["name"]), 'astat-ok', '&#10003;', 'afile afile-assigned')
            st.markdown(f'<div class="assign-wrap"><div class="assign-hdr"><span>File Assignment</span>'
                        f'<span>{bool(fcp_file) + bool(fcp_cw)} of 2 uploaded</span></div>'
                        f'<div class="arow {row[0]}"><span class="aco">NWAG ratebook <span class="ab-req">Required</span></span>'
                        f'<span class="{row[4]}">{row[1]}</span><span class="astat {row[2]}">{row[3]}</span></div>'
                        f'<div class="arow {cw_row[0]}"><span class="aco">Countrywide ratebook</span>'
                        f'<span class="{cw_row[4]}">{cw_row[1]}</span><span class="astat {cw_row[2]}">{cw_row[3]}</span></div></div>',
                        unsafe_allow_html=True)

            if fcp_file or fcp_cw:
                spacer(8)
                _, clr = st.columns([5, 1])
                with clr:
                    if st.button("Clear", type="secondary", key="fcp_clear_btn"):
                        st.session_state.fcp_file = None
                        st.session_state.fcp_cw_file = None
                        st.session_state.fcp_upload_reset += 1
                        st.session_state.fcp_run_status = "idle"
                        st.rerun()

        # ── Configuration / readiness / run ───────────────────────────────────
        with R:
            st.markdown('<div class="sec-label">&#9881; &nbsp;Configuration</div>', unsafe_allow_html=True)
            st.markdown('<p class="f-label">&#128193; &nbsp;Save Location</p>', unsafe_allow_html=True)
            typed = st.text_input("fcp_save_path", value=st.session_state.fcp_save_dir,
                                  placeholder="Paste path or click Browse", label_visibility="collapsed")
            if typed != st.session_state.fcp_save_dir:
                st.session_state.fcp_save_dir = typed.strip().strip('"')
            if st.button("Browse", key="fcp_browse"):
                folder = browse_folder()
                if folder: st.session_state.fcp_save_dir = folder; st.rerun()
            sdv = st.session_state.fcp_save_dir
            if sdv:
                st.markdown(f'<p class="f-ok">&#10003; &nbsp;{_html.escape(("…"+sdv[-38:]) if len(sdv)>40 else sdv)}</p>', unsafe_allow_html=True)
            else:
                st.markdown('<p class="f-hint">Browse your device or paste the full folder path</p>', unsafe_allow_html=True)
            spacer(6)

            rb_ok = bool(fcp_file) and not info["error"] and not missing
            if not fcp_file:
                rb_sub = "Not uploaded"
            elif info["error"]:
                rb_sub = "Can't be used — see File Assignment"
            elif missing:
                rb_sub = "Missing a sheet — see File Assignment"
            else:
                rb_sub = f'{_html.escape(info["state"])} ({info["state_abb"]}) &middot; effective {info["effective"]}'
            checks = [
                (rb_ok, "NWAG ratebook", rb_sub, "NWAG ratebook"),
                (bool(sdv), "Save location", _html.escape(("…"+sdv[-36:]) if len(sdv)>38 else sdv) if sdv else "Not yet selected",
                 "save location"),
            ]
            if cw_error:       # optional, but a file that was uploaded must open
                checks.insert(1, (False, "Countrywide ratebook", "Can't be opened — see File Assignment",
                                  "Countrywide ratebook"))
            st.markdown('<div class="sec-label">&#128203; &nbsp;Readiness</div>', unsafe_allow_html=True)
            st.markdown('<div class="rdy-card">' + "".join(fcp_rdy(ok, t, s) for ok, t, s, _ in checks) + '</div>',
                        unsafe_allow_html=True)
            blockers = [b for ok, _, _, b in checks if not ok]

            step = st.session_state.fcp_confirm_step
            if step == "idle":
                if not blockers:
                    st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                    if st.button("Create Rate Pages", key="fcp_run_btn", use_container_width=True):
                        st.session_state.fcp_confirm_step = "confirm"; st.session_state.fcp_run_status = "idle"; st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)
                else:
                    st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                    st.button(f"Waiting — {', '.join(blockers)}", key="fcp_run_btn_dis", use_container_width=True, disabled=True)
                    st.markdown('</div>', unsafe_allow_html=True)

            elif step == "confirm":
                st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                st.button("Create Rate Pages", key="fcp_run_btn_cfm", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                st.markdown('<div class="warn-box"><div class="wb-head"><span class="wb-icon">⚠️</span><span class="wb-title">Close &amp; save all open Excel files</span></div><p class="wb-body">The builder needs exclusive access to the workbooks. Please save and close any open <code>.xlsx</code> / <code>.xlsm</code> files before proceeding.</p></div>', unsafe_allow_html=True)
                spacer(8)
                bc1, bc2 = st.columns(2)
                with bc1:
                    if st.button("Cancel", key="fcp_cancel_btn", use_container_width=True, type="secondary"):
                        st.session_state.fcp_confirm_step = "idle"; st.rerun()
                with bc2:
                    if st.button("Proceed", key="fcp_proceed_btn", use_container_width=True, type="primary"):
                        st.session_state.fcp_confirm_step = "processing"; st.rerun()

            elif step == "processing":
                st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                st.button("Processing Excel...", key="fcp_run_btn_proc", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                loader_ph = st.empty()
                def fcp_progress(msg):
                    loader_ph.markdown(f'<div class="inline-loader"><div class="spin-ring"></div><div><div class="loader-label">Creating Excel rate pages…</div><div class="loader-sub">{_html.escape(msg)}</div></div></div>', unsafe_allow_html=True)
                fcp_progress("Please wait while the workbook is processed.")
                from FCP.FCPRatePages import run as run_fcp_rate_pages
                try:
                    st.session_state.fcp_result = run_fcp_rate_pages(
                        folder_selected=st.session_state.fcp_save_dir,
                        nwag_ratebook=fcp_file["bytes"] if fcp_file else None,
                        cw_ratebook=fcp_cw["bytes"] if fcp_cw else None,
                        pages=[p.code for p in chosen],
                        progress_callback=fcp_progress)
                    st.session_state.fcp_run_status = "success"; st.session_state.fcp_pdf_status = "idle"
                except Exception as e:
                    import traceback; traceback.print_exc()
                    st.session_state.fcp_run_status = "error"; st.session_state.fcp_run_msg = str(e)
                st.session_state.fcp_confirm_step = "idle"; st.rerun()

            elif step == "pdf_processing":
                st.markdown('<div class="btn-wait">', unsafe_allow_html=True)
                st.button("Generating PDF...", key="fcp_pdf_btn_proc", use_container_width=True, disabled=True)
                st.markdown('</div>', unsafe_allow_html=True)
                loader_ph2 = st.empty()
                def fcp_pdf_progress(msg):
                    loader_ph2.markdown(f'<div class="inline-loader"><div class="spin-ring"></div><div><div class="loader-label">Converting to PDF…</div><div class="loader-sub">{_html.escape(msg)}</div></div></div>', unsafe_allow_html=True)
                from FCP.FCPRatePages import generate_pdf_only as fcp_generate_pdf_only
                try:
                    res = st.session_state.fcp_result
                    fcp_pdf_progress(Path(res["xlsx"]).name)
                    fcp_generate_pdf_only(res["xlsx"], res["pdf"], progress_callback=fcp_pdf_progress)
                    st.session_state.fcp_pdf_status = "success"
                except Exception as e:
                    import traceback; traceback.print_exc()
                    st.session_state.fcp_pdf_status = "error"; st.session_state.fcp_run_msg = str(e)
                st.session_state.fcp_confirm_step = "idle"; st.rerun()

            if st.session_state.fcp_run_status == "success" and st.session_state.fcp_result:
                res = st.session_state.fcp_result
                spacer(10)
                st.success(f"&#10003;  Excel created: {Path(res['xlsx']).name}")
                # What the build left out or rounded (from the Input File's settings): worth a look before filing
                for n in res.get("notes", []):
                    (st.warning if n["level"] == "warning" else st.info)(n["text"])
                if st.session_state.fcp_pdf_status != "success":
                    st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                    if st.button("Generate PDF Document", key="fcp_gen_pdf_btn", use_container_width=True):
                        st.session_state.fcp_confirm_step = "pdf_processing"; st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)
                    if st.session_state.fcp_pdf_status == "error":
                        st.error(f"PDF Error: {st.session_state.fcp_run_msg}")
                else:
                    st.success(f"&#10003;  PDF created: {Path(res['pdf']).name}")
            elif st.session_state.fcp_run_status == "error":
                spacer(10); st.error(st.session_state.fcp_run_msg)

            spacer(24)
            st.markdown('<div style="padding-top:14px;border-top:1px solid var(--border);"><p style="font-size:10px;color:#8892A4;letter-spacing:0.8px;text-transform:uppercase;text-align:center;margin:0;line-height:1.9;">Nationwide Insurance &nbsp;&middot;&nbsp; Farm CP Analytics Division<br>Internal Use Only</p></div>', unsafe_allow_html=True)


# ─── OTHER LOBs ───────────────────────────────────────────────────────────────
elif active_tool not in _SERVICE_TOOLS:
    CS = {
        "General Liability": ("&#9878;",  "General Liability", 'Wire up your GL backend in the <code>elif active_lob == "General Liability"</code> block.'),
        "Work Comp":         ("&#128119;", "Work Comp",         'Wire up your Work Comp backend in the <code>elif active_lob == "Work Comp"</code> block.'),
    }
    ic, ti, de = CS[active_lob]
    st.markdown(f"""
    <div class="coming-soon">
      <div class="cs-icon">{ic}</div>
      <div class="cs-title">{ti} Rate Pages</div>
      <div class="cs-sub">{de}</div>
      <div class="cs-tag">Coming Soon</div>
    </div>""", unsafe_allow_html=True)


# ─── TRACKED PAGES COMPARATOR — helper functions ──────────────────────────────

# Shown under the Generate buttons, so it is easy to see which version is running.
_CMP_ENGINE_VERSION = "v9 (15-Dec-2026)"
try:    # changes whenever app.py changes: results made by older code are not offered again
    _CMP_ENGINE_ID = hashlib.sha1(Path(__file__).read_bytes().replace(b"\r\n", b"\n")).hexdigest()[:7]
except Exception:
    _CMP_ENGINE_ID = "dev"

def _cmp_file_bytes(uploaded_file) -> bytes:
    if hasattr(uploaded_file, "seek"):
        uploaded_file.seek(0)
    return uploaded_file.read()

def _cmp_detect_engine(name: str) -> str:
    return "xlrd" if name.lower().endswith(".xls") else "openpyxl"

def _cmp_read_excel_sheets(raw: bytes, filename: str) -> Dict[str, pd.DataFrame]:
    engine = _cmp_detect_engine(filename)
    try:
        buf = io.BytesIO(raw)
        xl  = pd.ExcelFile(buf, engine=engine)
        result: Dict[str, pd.DataFrame] = {}
        for sheet in xl.sheet_names:
            buf.seek(0)
            df = pd.read_excel(buf, sheet_name=sheet, header=None, dtype=str, engine=engine)
            result[sheet] = df.fillna("")
        return result
    except Exception as exc:
        st.error(f"Could not read **{filename}**: {exc}")
        return {}

def _cmp_cell_str(val) -> str:
    s = str(val).strip() if val is not None else ""
    if re.fullmatch(r"-?\d+\.0+", s):
        s = s[: s.index(".")]
    return s

def _cmp_esc(text: str) -> str:
    return str(text).replace("&","&amp;").replace("<","&lt;").replace(">","&gt;").replace('"',"&quot;")

def _cmp_compare_dataframes(old_df: pd.DataFrame, new_df: pd.DataFrame):
    nr = max(len(old_df), len(new_df))
    nc = max(
        len(old_df.columns) if len(old_df) else 0,
        len(new_df.columns) if len(new_df) else 0,
    )
    if nc == 0:
        empty = pd.DataFrame()
        return empty, empty, {}, {}, {"total_rows":0,"total_cols":0,"added_rows":0,"deleted_rows":0,"changed_rows":0,"changed_cells":0}

    old_a = old_df.reindex(range(nr)).reindex(columns=range(nc)).fillna("")
    new_a = new_df.reindex(range(nr)).reindex(columns=range(nc)).fillna("")
    old_row_range = set(range(len(old_df))); new_row_range = set(range(len(new_df)))
    cell_status: dict = {}; row_status: dict = {}
    added_rows = deleted_rows = changed_rows = changed_cells = 0
    for i in range(nr):
        in_old = i in old_row_range; in_new = i in new_row_range
        if in_new and not in_old:
            row_status[i] = "added"; added_rows += 1
            for j in range(nc): cell_status[(i,j)] = "added"
        elif in_old and not in_new:
            row_status[i] = "deleted"; deleted_rows += 1
            for j in range(nc): cell_status[(i,j)] = "deleted"
        else:
            row_changed = False
            for j in range(nc):
                ov = _cmp_cell_str(old_a.iat[i,j]); nv = _cmp_cell_str(new_a.iat[i,j])
                if ov != nv:
                    cell_status[(i,j)] = "changed"; row_changed = True; changed_cells += 1
                else:
                    cell_status[(i,j)] = "same"
            if row_changed: row_status[i] = "changed"; changed_rows += 1
            else: row_status[i] = "same"
    return old_a, new_a, cell_status, row_status, {
        "total_rows":nr,"total_cols":nc,"added_rows":added_rows,
        "deleted_rows":deleted_rows,"changed_rows":changed_rows,"changed_cells":changed_cells,
    }

def _cmp_is_index(name) -> bool:
    return str(name).strip().lower() == "index"

def _cmp_sheet_order(old_names, new_names) -> List[str]:
    """Sheet order for tracked pages: Index first, then the Proposed Pages order.
    A deleted sheet (only in Current Pages) is placed right after the sheet that
    preceded it in Current Pages."""
    ordered = list(new_names)
    prev = None
    for name in old_names:
        if name not in ordered:
            ordered.insert(ordered.index(prev) + 1 if prev is not None else 0, name)
        prev = name
    ordered.sort(key=lambda n: not _cmp_is_index(n))  # stable: only moves Index
    return ordered

_MAX_DISP = 1000

def _cmp_render_diff_table(old_a, new_a, cell_status, row_status, max_rows=_MAX_DISP) -> str:
    nr = len(old_a); nc = len(old_a.columns)
    col_headers = [get_column_letter(j+1) for j in range(nc)]
    parts = ['<div class="cmp-diff-wrap"><table class="cmp-diff"><thead><tr>']
    parts.append('<th class="cmp-rn">#</th>')
    for ch in col_headers: parts.append(f"<th>{ch}</th>")
    parts.append("</tr></thead><tbody>")
    show = min(nr, max_rows)
    for i in range(show):
        rs = row_status.get(i,"same")
        row_cls = {"added":"cmp-r-added","deleted":"cmp-r-deleted"}.get(rs,"")
        parts.append(f'<tr class="{row_cls}">')
        parts.append(f'<td class="cmp-rn">{i+1}</td>')
        for j in range(nc):
            cs = cell_status.get((i,j),"same")
            ov = _cmp_esc(_cmp_cell_str(old_a.iat[i,j])); nv = _cmp_esc(_cmp_cell_str(new_a.iat[i,j]))
            if rs == "added":
                cell_cls = "cmp-c-added"; inner = f'<span class="cmp-val-only">{nv}</span>'
            elif rs == "deleted":
                cell_cls = "cmp-c-deleted"; inner = f'<span class="cmp-val-only">{ov}</span>'
            elif cs == "changed":
                cell_cls = "cmp-c-changed"
                if ov and nv: inner = f'<span class="cmp-val-old">{ov}</span><span class="cmp-val-new">{nv}</span>'
                else: inner = f'<span class="cmp-val-only">{nv or ov}</span>'
            else:
                cell_cls = ""; inner = f'<span class="cmp-val-only">{nv}</span>'
            td_cls = f' class="{cell_cls}"' if cell_cls else ""
            parts.append(f"<td{td_cls}>{inner}</td>")
        parts.append("</tr>")
    if nr > max_rows:
        parts.append(f'<tr><td colspan="{nc+1}" class="cmp-truncation-note">&#9888; Showing first {max_rows:,} of {nr:,} rows. Download the Excel report to view all rows.</td></tr>')
    parts.append("</tbody></table></div>")
    return "".join(parts)

# ── Excel export fills / fonts / borders ──────────────────────────────────────
_CMP_FILL_CHG     = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
_CMP_FILL_ADDED   = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
_CMP_FILL_DELETED = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
_CMP_FILL_HDR     = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
_CMP_FILL_SUM_HDR = PatternFill(start_color="1A4A7A", end_color="1A4A7A", fill_type="solid")
_CMP_FONT_HDR     = Font(color="FFFFFF", bold=True, name="Segoe UI", size=10)
_CMP_FONT_NORM    = Font(name="Segoe UI", size=10)
_CMP_FONT_BOLD    = Font(name="Segoe UI", size=10, bold=True)
_CMP_THIN_BDR = Border(
    left=Side(style="thin",color="D1D5DB"), right=Side(style="thin",color="D1D5DB"),
    top=Side(style="thin",color="D1D5DB"),  bottom=Side(style="thin",color="D1D5DB"),
)
_CMP_TAB_COLOR = {"new":"10B981","deleted":"EF4444","modified":"F59E0B","unchanged":"6B7280"}
_CMP_FILL_SBS_CHG_NEW  = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
_CMP_FILL_SBS_NEW_SHT  = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
_CMP_FILL_SBS_DEL_SHT  = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
_CMP_FILL_SBS_SEP      = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
_CMP_FILL_SBS_HDR_OLD  = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
_CMP_FILL_SBS_HDR_NEW  = PatternFill(start_color="1E6091", end_color="1E6091", fill_type="solid")
_CMP_FILL_SBS_HDR_SEP  = PatternFill(start_color="2D2D2D", end_color="2D2D2D", fill_type="solid")
_CMP_FONT_STRIKE       = Font(name="Segoe UI", size=10, strike=True, color="C00000")
_CMP_FONT_SBS_HDR      = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
_CMP_BDR_SEP = Border(
    left=Side(style="medium",color="595959"), right=Side(style="medium",color="595959"),
    top=Side(style="thin",color="D0D0D0"),    bottom=Side(style="thin",color="D0D0D0"),
)

def _cmp_auto_width(ws):
    for col_cells in ws.columns:
        max_len = 0; col_letter = get_column_letter(col_cells[0].column)
        for cell in col_cells:
            value = cell.value
            if value is None or value == "": continue
            text = str(value)
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                try: text = _cmp_format_number(value, cell.number_format)
                except Exception: pass
            max_len = max(max_len, len(text))
        ws.column_dimensions[col_letter].width = min(max_len + 4, 60)

def _cmp_apply_border(ws, max_row, max_col):
    for r in range(1, max_row+1):
        for c in range(1, max_col+1):
            ws.cell(r,c).border = _CMP_THIN_BDR

_CMP_SRC_WB_CACHE: Dict[str, object] = {}

def _cmp_load_src_wb(raw, filename):
    """The rate page opened with openpyxl, to copy values, number formats and styles.
    Kept for this run, so the tracked pages and the summary report read it once."""
    if not raw: return None
    key = hashlib.sha1(raw).hexdigest()
    if key not in _CMP_SRC_WB_CACHE:
        if len(_CMP_SRC_WB_CACHE) >= 2: _CMP_SRC_WB_CACHE.clear()
        wb = None
        if filename.lower().endswith(".xls"):
            st.warning(f"**{filename}** is an old .xls file, so its number formats (decimal places) "
                       "cannot be read. Save it as .xlsx for exact formatting.", icon="⚠️")
        else:
            try: wb = openpyxl.load_workbook(io.BytesIO(raw))
            except Exception as exc:
                st.warning(f"Could not read the formatting of **{filename}** ({exc}). "
                           "Values are copied without their number formats.", icon="⚠️")
        _CMP_SRC_WB_CACHE[key] = wb
    return _CMP_SRC_WB_CACHE[key]

def _cmp_copy_print_settings(target_ws, src_wb, sheet_name):
    if src_wb is None or sheet_name not in src_wb.sheetnames: return
    try:
        src_ws = src_wb[sheet_name]
        src_ps = src_ws.page_setup; tgt_ps = target_ws.page_setup
        for attr in ('orientation','paperSize','scale','firstPageNumber','pageOrder',
                     'usePrinterDefaults','blackAndWhite','draft','cellComments',
                     'useFirstPageNumber','horizontalDpi','verticalDpi','copies','errors',
                     'fitToWidth','fitToHeight'):
            try:
                val = getattr(src_ps, attr, None)
                if val is not None: setattr(tgt_ps, attr, val)
            except: pass
        src_pm = src_ws.page_margins; tgt_pm = target_ws.page_margins
        for attr in ('left','right','top','bottom','header','footer'):
            try:
                val = getattr(src_pm, attr, None)
                if val is not None: setattr(tgt_pm, attr, val)
            except: pass
        target_ws.HeaderFooter = copy.deepcopy(src_ws.HeaderFooter)
        if src_ws.sheet_properties.pageSetUpPr is not None:
            target_ws.sheet_properties.pageSetUpPr = copy.copy(src_ws.sheet_properties.pageSetUpPr)
        if src_ws.print_title_rows: target_ws.print_title_rows = src_ws.print_title_rows
    except: pass

def _cmp_copy_cell_style(src_cell, dst_cell):
    if src_cell is None: return
    for attr, copy_fn in [
        ('font', copy.copy), ('alignment', copy.copy),
        ('border', copy.copy), ('number_format', None),
    ]:
        try:
            val = getattr(src_cell, attr, None)
            if val is None: continue
            if attr == 'number_format':
                if val and val != 'General': dst_cell.number_format = val
            else:
                setattr(dst_cell, attr, copy_fn(val))
        except: pass
    try:
        if src_cell.fill is not None and src_cell.fill.fill_type not in (None, "none"):
            dst_cell.fill = copy.copy(src_cell.fill)
    except: pass

_CMP_NUM_TEXT = re.compile(r"-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][-+]?\d+)?")

def _cmp_to_number(text):
    """The number in pandas' text for a cell, or None ("007", "N/A" and "nan" stay text)."""
    if not isinstance(text, str) or not _CMP_NUM_TEXT.fullmatch(text.strip()): return None
    return float(text)

def _cmp_is_number(value) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)

def _cmp_fmt_of(cell):
    return cell.number_format if cell is not None else None

def _cmp_set_value(cell, src_cell, text):
    """Write a value the way the original rate page holds it (a number stays a number,
    so its number format applies: 1 with format 0.000 shows as 1.000).
    `text` is the value read by pandas; used for .xls files and formula results."""
    if src_cell is None:
        cell.value = None if text == "" else text
    elif src_cell.data_type == "f":
        num = _cmp_to_number(text)
        cell.value = num if num is not None else (text or None)
    else:
        cell.value = src_cell.value
        if src_cell.data_type == "s" and cell.value is not None: cell.data_type = "s"

_CMP_FMT_TOKEN = re.compile(r'''"[^"]*"|\\.|_.|\*.|\[[^\]]*\]|.''', re.DOTALL)

def _cmp_format_number(value, fmt: str, lossless: bool = False) -> str:
    """Render a number as Excel shows it with number format `fmt` (decimals, thousands
    separator, currency, percent, literal text). With lossless=True the format's
    decimal places are a minimum: more are shown rather than rounding the value."""
    general = str(int(value)) if value == int(value) else format(value, ".11g")
    if not fmt or fmt.lower() in ("general", "@"): return general
    sections = [[]]
    for tok in _CMP_FMT_TOKEN.findall(fmt):
        if tok == ";": sections.append([])
        else: sections[-1].append(tok)
    sign = "-" if value < 0 else ""
    if value < 0 and len(sections) > 1: tokens, sign = sections[1], ""
    elif value == 0 and len(sections) > 2: tokens = sections[2]
    else: tokens = sections[0]
    prefix = ""; pattern = ""; suffix = ""; percents = 0
    for tok in tokens:
        if tok in ("0", "#", "?", ",", ".") and not suffix and (pattern or tok != ","):
            pattern += tok; continue
        if tok[0] == '"':            lit = tok[1:-1]
        elif tok[0] == "\\":         lit = tok[1]
        elif tok[0] in "_*":         lit = ""
        elif tok[0] == "[":          lit = tok[2:-1].split("-")[0] if tok.startswith("[$") else ""
        elif tok in "dmyhsE/":       return general          # dates, scientific, fractions
        else:
            lit = tok
            if tok == "%": percents += 1
        if pattern: suffix += lit
        else:       prefix += lit
    if not any(ch in pattern for ch in "0#?"):
        return (sign + prefix + pattern + suffix).strip()
    int_part, _, dec_part = pattern.partition(".")
    scale = len(int_part) - len(int_part.rstrip(","))
    if not dec_part: int_part = int_part.rstrip(",")
    else: scale += len(dec_part) - len(dec_part.rstrip(",")); dec_part = dec_part.rstrip(",")
    # Excel keeps 15 significant digits, so float noise (1.1620000000000001) is not a digit
    num = abs(Decimal(format(float(value), ".15g"))) * (Decimal(100) ** percents) / (Decimal(1000) ** scale)
    if lossless:
        exp = num.normalize().as_tuple().exponent
        if isinstance(exp, int) and min(10, -exp) > len(dec_part):
            dec_part += "0" * (min(10, -exp) - len(dec_part))
    num = num.quantize(Decimal(1).scaleb(-len(dec_part)), rounding=ROUND_HALF_UP)
    whole, _, frac = f"{num:f}".partition(".")
    min_frac = len(dec_part.rstrip("#"))
    frac = frac[:min_frac] + frac[min_frac:].rstrip("0")
    min_whole = int_part.count("0")
    whole = whole.lstrip("0").zfill(min_whole)
    if "," in int_part and whole:
        head = len(whole) % 3 or 3
        whole = ",".join([whole[:head]] + [whole[k:k+3] for k in range(head, len(whole), 3)])
    if num == 0: sign = ""
    return (sign + prefix + whole + ("." + frac if frac else "") + suffix).strip()

def _cmp_display_text(src_cell, text, fallback_fmt=None) -> str:
    """The value exactly as the rate page shows it (1 with format 0.0000 -> "1.0000").
    `fallback_fmt` is the Proposed Pages' number format: a number whose own cell has
    no number format gets at least the proposed decimal places, never fewer digits."""
    fmt = None
    if src_cell is None:
        value = _cmp_to_number(text)
        if value is None: return text
    else:
        value = src_cell.value; fmt = src_cell.number_format
        if src_cell.data_type == "f":
            value = _cmp_to_number(text)
            if value is None: return text
    if value is None: return ""
    if isinstance(value, bool): return "TRUE" if value else "FALSE"
    if _cmp_is_number(value):
        lossless = False
        if (not fmt or fmt == "General") and fallback_fmt and fallback_fmt != "General":
            fmt, lossless = fallback_fmt, True
        try: return _cmp_format_number(value, fmt, lossless)
        except Exception: return text
    if isinstance(value, str): return value.strip()
    return text

def _cmp_adopt_fmt(cell, new_src_cell):
    """A Current Pages number left in General gets the Proposed Pages' number format
    (0.95 -> 0.9500), unless that format would round it."""
    fmt = _cmp_fmt_of(new_src_cell)
    if not _cmp_is_number(cell.value) or cell.number_format not in (None, "General") or not fmt or fmt == "General": return
    try:
        if _cmp_format_number(cell.value, fmt) == _cmp_format_number(cell.value, fmt, True): cell.number_format = fmt
    except Exception: pass

def _cmp_shown_changed(old_src_ws, new_src_ws, row, col, old_val, new_val) -> bool:
    """False when both pages show the same text for a changed value (the difference
    is beyond the decimal places the pages display), so nothing is marked."""
    o = old_src_ws.cell(row, col) if old_src_ws else None
    n = new_src_ws.cell(row, col) if new_src_ws else None
    return _cmp_display_text(o, old_val, _cmp_fmt_of(n)) != _cmp_display_text(n, new_val)

def _cmp_page_changed(old_a, new_a, cell_status, old_src_ws, new_src_ws) -> bool:
    """True when a page in both files shows a different value somewhere: a row added
    or removed that holds a value, or a cell whose shown text differs. The same test
    that marks a cell on the tracked page, so a difference beyond the decimal places
    the pages display does not count. Same for Side-by-Side and Inline."""
    for (i, j), cs in cell_status.items():
        if cs == "same": continue
        ov = _cmp_cell_str(old_a.iat[i, j]); nv = _cmp_cell_str(new_a.iat[i, j])
        if cs != "changed":                     # the whole row was added or removed
            if ov or nv: return True
        elif _cmp_shown_changed(old_src_ws, new_src_ws, i + 1, j + 1, ov, nv):
            return True
    return False

# ── Pages to include ──────────────────────────────────────────────────────────
_CMP_SCOPE_CHANGED = "Changed pages only"
_CMP_SCOPE_ALL     = "Entire rate pages"
_CMP_SCOPES        = [_CMP_SCOPE_CHANGED, _CMP_SCOPE_ALL]   # the first one is the default
_CMP_SCOPE_HELP    = ("Changed pages only: just the pages that were added, deleted or show a changed "
                      "value, and an Index that lists only those pages.\n"
                      "Entire rate pages: every page, changed or not, and the full Index.")

def _cmp_src_ws(src_wb, name):
    """Sheet `name` of an openpyxl workbook, or None."""
    try: return src_wb[name] if src_wb is not None and name in src_wb.sheetnames else None
    except Exception: return None

def _cmp_page_plan(old_sheets, new_sheets, new_only, deleted_only, sheet_data, old_src_wb, new_src_wb, changed_only) -> dict:
    """Which pages the tracked pages hold, in tab order (the Index first, then the
    Proposed Pages order, a deleted page where it was in Current Pages).
    Entire rate pages: every page. Changed pages only: the new pages, the deleted pages
    and the pages that show a changed value (_cmp_page_changed), i.e. exactly the pages
    the Index marks green, red or yellow; the Index is kept and lists only those.
    A page whose values differ only where the page does not show it (beyond its displayed
    decimal places, or blank rows) shows no change: listed in "hidden" and left out."""
    order = _cmp_sheet_order(old_sheets, new_sheets)
    changed: Set[str] = set(); hidden: List[str] = []
    for name in order:
        if _cmp_is_index(name) or name in new_only or name in deleted_only: continue
        if name in sheet_data: oa, na, cs, _ = sheet_data[name]
        else: oa, na, cs, _, _ = _cmp_compare_dataframes(old_sheets[name], new_sheets[name])
        if all(s == "same" for s in cs.values()): continue
        if _cmp_page_changed(oa, na, cs, _cmp_src_ws(old_src_wb, name), _cmp_src_ws(new_src_wb, name)):
            changed.add(name)
        else:
            hidden.append(name)
    all_pages = [n for n in order if not _cmp_is_index(n)]
    pages = [n for n in all_pages if n in new_only or n in deleted_only or n in changed] if changed_only else all_pages
    keep = set(pages)
    return {
        "changed_only": bool(changed_only),
        "names":     [n for n in order if _cmp_is_index(n) or n in keep],   # sheets of the tracked pages
        "has_index": any(_cmp_is_index(n) for n in order),
        "total":     len(all_pages),                                       # pages in the two files together
        "pages":     len(pages),                                           # pages in the tracked pages
        "new":       [n for n in pages if n in new_only],
        "deleted":   [n for n in pages if n in deleted_only],
        "changed":   changed,
        "unchanged": [n for n in pages if n not in new_only and n not in deleted_only and n not in changed],
        "hidden":    hidden,
    }

def _cmp_plural(n, word) -> str:
    return f"{n:,} {word}" + ("" if n == 1 else "s")

def _cmp_plan_summary(plan) -> str:
    """One line (HTML) saying what the tracked pages hold, e.g.
    "Changed pages only: 12 of 140 pages (2 new · 1 deleted · 9 changed), plus the Index"."""
    parts = [f"{len(plan['new']):,} new", f"{len(plan['deleted']):,} deleted", f"{len(plan['changed']):,} changed"]
    if not plan["changed_only"]: parts.append(f"{len(plan['unchanged']):,} unchanged")
    if plan["changed_only"]:
        head = f"<strong>{_CMP_SCOPE_CHANGED}</strong>: {plan['pages']:,} of {_cmp_plural(plan['total'], 'page')}"
    else:
        head = f"<strong>{_CMP_SCOPE_ALL}</strong>: all {_cmp_plural(plan['total'], 'page')}"
    text = head + " (" + " &middot; ".join(parts) + ")"
    if plan["has_index"] and plan["pages"]: text += ", plus the Index"
    if plan["changed_only"] and plan["hidden"]:
        n = len(plan["hidden"])
        text += (f". {_cmp_plural(n, 'page')} {'differs' if n == 1 else 'differ'} only where the page does not "
                 f"show it (beyond the decimal places displayed), so {'it is' if n == 1 else 'they are'} not included")
    return text + "."

def _cmp_column_widths(src_ws):
    """Yield (column index, width). openpyxl stores adjacent equal-width columns as
    one min..max entry, so expand it; otherwise numbers can show as ####."""
    for col_ltr, cd in src_ws.column_dimensions.items():
        if cd.width is None: continue
        first = cd.min or openpyxl.utils.column_index_from_string(col_ltr)
        last = max(first, min(cd.max or first, src_ws.max_column))
        for idx in range(first, last + 1): yield idx, cd.width

def _cmp_copy_merges(src_ws, dst_ws, col_offset=0):
    """Repeat the original page's merged cells. A range is left unmerged if merging
    it would hide a value in the tracked page (rows can shift between versions)."""
    if src_ws is None: return
    for rng in list(src_ws.merged_cells.ranges):
        min_col, min_row, max_col, max_row = rng.bounds
        hidden = any(dst_ws.cell(r, c + col_offset).value is not None
                     for r in range(min_row, max_row+1) for c in range(min_col, max_col+1)
                     if (r, c) != (min_row, min_col))
        if not hidden:
            dst_ws.merge_cells(start_row=min_row, start_column=min_col+col_offset,
                               end_row=max_row, end_column=max_col+col_offset)

def _cmp_text_width(text, font) -> float:
    """Approximate column width (Excel units) needed to show `text` on one line."""
    units = sum(0.5 if ch in " .,:;'|!il()-" else 1.4 if ch in "%MWmw" else 1.0 for ch in text)
    size = (font.size if font is not None and font.size else 11)
    bold = 1.08 if font is not None and font.bold else 1.0
    return units * (size / 10.0) * 1.07 * bold + 2

def _cmp_fit_columns(ws, rich=None) -> bool:
    """Widen (never narrow) columns so every number, and every "old  new" tracked
    value, is fully visible. Returns True if any column was widened."""
    rich = rich or {}
    spanning = [r for r in ws.merged_cells.ranges if r.max_col > r.min_col]
    needed: Dict[str, float] = {}
    for row in ws.iter_rows():
        for cell in row:
            value = cell.value
            if value is None or any(cell.coordinate in r for r in spanning): continue
            if cell.coordinate in rich:
                text = "  ".join(v for v in rich[cell.coordinate] if v)
            elif _cmp_is_number(value):
                try: text = _cmp_format_number(value, cell.number_format)
                except Exception: text = str(value)
            else:
                continue  # ordinary text keeps the original page's layout
            col = cell.column_letter
            needed[col] = max(needed.get(col, 0), min(_cmp_text_width(text, cell.font), 60))
    widened = False
    for col, width in needed.items():
        current = ws.column_dimensions[col].width if col in ws.column_dimensions else 8.43
        if width > current:
            ws.column_dimensions[col].width = round(width, 2); widened = True
    return widened

def _cmp_font_with_strike(src_font):
    if src_font is None: return _CMP_FONT_STRIKE
    try:
        return Font(name=src_font.name, size=src_font.size, bold=src_font.bold,
                    italic=src_font.italic, underline=src_font.underline, strike=True,
                    color="C00000", vertAlign=src_font.vertAlign,
                    charset=src_font.charset, scheme=src_font.scheme)
    except: return _CMP_FONT_STRIKE

def _cmp_copy_row_col_dims(src_ws, dst_ws):
    if src_ws is None: return
    try:
        for row_idx, rd in src_ws.row_dimensions.items():
            if rd.height is not None: dst_ws.row_dimensions[row_idx].height = rd.height
        for col_idx, width in list(_cmp_column_widths(src_ws)):
            dst_ws.column_dimensions[get_column_letter(col_idx)].width = width
    except: pass

# ── Tracked pages Index ───────────────────────────────────────────────────────
# The same plain one-column Index as the rate pages. The only addition is a light
# background on an entry: green when the page is new, red when it was deleted, yellow
# when it shows a changed value. Excel's own Good / Bad / Neutral (yellow) fills.
_CMP_IDX_FILL = {
    "New":     PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),
    "Deleted": PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"),
    "Changed": PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid"),
}

def _cmp_find_index(src_wb):
    """The rate pages' own Index sheet, or None."""
    if src_wb is None: return None
    return next((s for s in src_wb.worksheets if _cmp_is_index(s.title)), None)

def _cmp_link_sheet(link) -> str:
    """The sheet an internal hyperlink points to ("#'MBCP'!A1" -> "MBCP"), else ""."""
    if link is None: return ""
    ref = link.location or ""
    if not ref:
        target = link.target or ""
        if not target.startswith("#"): return ""   # a web or file link, not a sheet
        ref = target[1:]
    sheet = (ref.rsplit("!", 1)[0] if "!" in ref else ref).strip()
    if len(sheet) >= 2 and sheet[0] == sheet[-1] == "'":
        sheet = sheet[1:-1].replace("''", "'")
    return sheet

def _cmp_index_labels(index_ws) -> Dict[str, str]:
    """Sheet name -> the text the rate pages' own Index shows for that sheet."""
    labels: Dict[str, str] = {}
    if index_ws is None: return labels
    for row in index_ws.iter_rows():
        for cell in row:
            sheet = _cmp_link_sheet(getattr(cell, "hyperlink", None))
            if sheet and sheet not in labels and cell.value not in (None, ""):
                labels[sheet] = str(cell.value).strip()
    return labels

def _cmp_sheet_label(name, labels, other_labels, src_wb, df) -> str:
    """How the Index names a page: as the rate pages' own Index does, otherwise the
    page's title in A1 (what the Index generators use), otherwise the sheet name."""
    for lab in (labels, other_labels):
        if lab.get(name): return lab[name]
    value = None
    if src_wb is not None and name in src_wb.sheetnames:
        value = src_wb[name]["A1"].value
    elif df is not None and not df.empty:
        value = df.iat[0, 0]
    text = str(value).strip() if value is not None else ""
    return text or name

def _cmp_build_tracked_index(wb, ws, names, new_only, deleted_only, old_sheets, new_sheets, old_src_wb, new_src_wb, changed=()):
    """Fill `ws` like the rate pages' own Index: their title (if they have one) and one
    column of links, one per sheet of the tracked pages in tab order. The only addition:
    a new page's entry has a light green background, a deleted page's a light red one,
    and a page in `changed` (shows a changed value, see _cmp_page_changed) a light yellow one."""
    new_idx, old_idx = _cmp_find_index(new_src_wb), _cmp_find_index(old_src_wb)
    new_labels, old_labels = _cmp_index_labels(new_idx), _cmp_index_labels(old_idx)
    src_idx, src_wb = (new_idx, new_src_wb) if new_idx is not None else (old_idx, old_src_wb)

    # Layout and look come from the rate pages' Index. BA/BOP: a title in A1 and the
    # links from A3 (Excel's Hyperlink style); CP: no title, links from A1.
    title_cell = link_cell = None
    for src in (new_idx, old_idx):
        if src is None: continue
        a1 = src["A1"]
        if title_cell is None and a1.value not in (None, "") and a1.hyperlink is None:
            title_cell = a1
        if link_cell is None:
            link_cell = next((c for row in src.iter_rows() for c in row
                              if _cmp_link_sheet(getattr(c, "hyperlink", None))), None)
    if title_cell is not None:
        _cmp_copy_cell_style(title_cell, ws.cell(1, 1, title_cell.value))
    first_row = link_cell.row if link_cell is not None else (3 if title_cell is not None else 1)
    col = link_cell.column if link_cell is not None else 1

    # Entries straight from the finished workbook, so the order is exactly the tab order.
    by_tab = {n[:31]: n for n in names}
    widest = 0.0
    row = first_row
    for sheet in wb.worksheets:
        if sheet is ws: continue
        name = by_tab.get(sheet.title, sheet.title)
        if name in deleted_only:
            status = "Deleted"
            label = _cmp_sheet_label(name, old_labels, new_labels, old_src_wb, old_sheets.get(name))
        else:
            status = "New" if name in new_only else ("Changed" if name in changed else "")
            label = _cmp_sheet_label(name, new_labels, old_labels, new_src_wb, new_sheets.get(name))
        cell = ws.cell(row, col, label)
        cell.hyperlink = Hyperlink(ref=cell.coordinate, location="'" + sheet.title.replace("'", "''") + "'!A1",
                                   tooltip=f"Go to sheet {sheet.title}")
        if link_cell is not None:
            _cmp_copy_cell_style(link_cell, cell)
        else:
            cell.font = Font(name="Arial", size=10, color="0563C1", underline="single")
        if status: cell.fill = _CMP_IDX_FILL[status]
        widest = max(widest, _cmp_text_width(label, cell.font))
        row += 1

    # The rate pages' column width (BA/BOP: 100), widened only when a label would not
    # fit, so a green/red/yellow background always covers the whole entry.
    src_width = dict(_cmp_column_widths(src_idx)).get(col) if src_idx is not None else None
    ws.column_dimensions[get_column_letter(col)].width = round(max(src_width or 0, min(widest + 2, 120)), 2)

    # Gridlines, tab colour, header/footer and margins as on the rate pages' Index.
    if src_idx is not None:
        ws.sheet_view.showGridLines = src_idx.sheet_view.showGridLines
        if src_idx.sheet_properties.tabColor is not None:
            ws.sheet_properties.tabColor = copy.copy(src_idx.sheet_properties.tabColor)
        _cmp_copy_print_settings(ws, src_wb, src_idx.title)

def _cmp_build_summary_sheet(wb, ordered, new_only, deleted_only, sheet_stats, old_fn, new_fn):
    ws = wb.create_sheet("📋 Summary", 0)
    ws.sheet_properties.tabColor = "0F2942"
    ws.merge_cells("A1:G1")
    c = ws["A1"]; c.value = "Excel Comparison Report"
    c.font = Font(name="Segoe UI",size=16,bold=True,color="0F2942")
    c.alignment = Alignment(horizontal="center",vertical="center"); ws.row_dimensions[1].height = 32
    for idx,(label,value) in enumerate([("Current Pages",old_fn),("Proposed Pages",new_fn),("Generated",datetime.now().strftime("%Y-%m-%d  %H:%M:%S"))], start=2):
        ws.cell(idx,1,label).font = _CMP_FONT_BOLD; ws.cell(idx,2,value).font = _CMP_FONT_NORM
    headers = ["Sheet Name","Status","Changed Cells","Added Rows","Deleted Rows","Changed Rows","Notes"]
    hr = 6
    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(hr,c_idx,h); cell.fill = _CMP_FILL_SUM_HDR; cell.font = _CMP_FONT_HDR
        cell.alignment = Alignment(horizontal="center",vertical="center")
    ws.row_dimensions[hr].height = 22
    STATUS_FILL = {
        "Added":     PatternFill(start_color="D1FAE5",end_color="D1FAE5",fill_type="solid"),
        "Deleted":   PatternFill(start_color="FEE2E2",end_color="FEE2E2",fill_type="solid"),
        "Modified":  PatternFill(start_color="FFF3CD",end_color="FFF3CD",fill_type="solid"),
        "Unchanged": PatternFill(start_color="F3F4F6",end_color="F3F4F6",fill_type="solid"),
    }
    for row_off, sname in enumerate(ordered, start=1):
        r = hr + row_off
        if sname in new_only:       status, sv, note = "Added", {}, "New sheet in revised file"
        elif sname in deleted_only: status, sv, note = "Deleted", {}, "Removed from revised file"
        else:
            sv = sheet_stats.get(sname, {})
            has_chg = sv.get("changed_cells",0)+sv.get("added_rows",0)+sv.get("deleted_rows",0) > 0
            status = "Modified" if has_chg else "Unchanged"; note = ""
        rf = STATUS_FILL.get(status)
        data = [sname, status, sv.get("changed_cells","—"), sv.get("added_rows","—"), sv.get("deleted_rows","—"), sv.get("changed_rows","—"), note]
        for ci, val in enumerate(data, start=1):
            cell = ws.cell(r,ci,val); cell.font = _CMP_FONT_NORM; cell.alignment = Alignment(vertical="center")
            if rf: cell.fill = rf
    _cmp_apply_border(ws, hr + len(ordered), len(headers)); _cmp_auto_width(ws)

def _cmp_build_highlighted_excel(old_sheets, new_sheets, ordered, new_only, deleted_only, sheet_stats, old_fn, new_fn, old_raw=None, new_raw=None) -> bytes:
    old_src_wb = _cmp_load_src_wb(old_raw, old_fn); new_src_wb = _cmp_load_src_wb(new_raw, new_fn)
    wb = openpyxl.Workbook(); wb.remove(wb.active)

    def _src(wb_obj, sn):
        try: return wb_obj[sn] if wb_obj is not None and sn in wb_obj.sheetnames else None
        except Exception: return None

    def _put(ws, r, col, text, src_ws):
        # the value as the rate page holds it, with its number format (decimal places)
        src_c = src_ws.cell(r, col) if src_ws is not None else None
        c = ws.cell(r, col); _cmp_set_value(c, src_c, text)
        if src_c is not None and src_c.number_format and src_c.number_format != "General":
            c.number_format = src_c.number_format
        return c

    for name in ordered:
        ws = wb.create_sheet(title=name[:31])
        if name in new_only:
            ws.sheet_properties.tabColor = _CMP_TAB_COLOR["new"]
            df = new_sheets.get(name, pd.DataFrame()); src_ws = _src(new_src_wb, name)
            if not df.empty:
                for i, row in enumerate(dataframe_to_rows(df, index=False, header=False), 1):
                    for j, val in enumerate(row, 1):
                        c = _put(ws, i, j, val, src_ws); c.fill = _CMP_FILL_ADDED; c.font = _CMP_FONT_NORM
                _cmp_apply_border(ws,len(df),len(df.columns)); _cmp_auto_width(ws)
        elif name in deleted_only:
            ws.sheet_properties.tabColor = _CMP_TAB_COLOR["deleted"]
            df = old_sheets.get(name, pd.DataFrame()); src_ws = _src(old_src_wb, name)
            if not df.empty:
                for i, row in enumerate(dataframe_to_rows(df, index=False, header=False), 1):
                    for j, val in enumerate(row, 1):
                        c = _put(ws, i, j, val, src_ws); c.fill = _CMP_FILL_DELETED; c.font = _CMP_FONT_NORM
                _cmp_apply_border(ws,len(df),len(df.columns)); _cmp_auto_width(ws)
        else:
            old_df = old_sheets.get(name, pd.DataFrame()); new_df = new_sheets.get(name, pd.DataFrame())
            old_a, new_a, cell_status, row_status, stats = _cmp_compare_dataframes(old_df, new_df)
            has_chg = stats["changed_cells"]+stats["added_rows"]+stats["deleted_rows"] > 0
            ws.sheet_properties.tabColor = _CMP_TAB_COLOR["modified"] if has_chg else _CMP_TAB_COLOR["unchanged"]
            old_src_ws = _src(old_src_wb, name); new_src_ws = _src(new_src_wb, name)
            nr, nc = len(new_a), len(new_a.columns)
            for i in range(nr):
                rs = row_status.get(i,"same")
                for j in range(nc):
                    cs = cell_status.get((i,j),"same")
                    if rs=="deleted": raw=old_a.iat[i,j]; fill=_CMP_FILL_DELETED; src_ws=old_src_ws
                    else: raw=new_a.iat[i,j]; fill=(_CMP_FILL_ADDED if rs=="added" else (_CMP_FILL_CHG if cs=="changed" else None)); src_ws=new_src_ws
                    cell = _put(ws, i+1, j+1, raw, src_ws); cell.font = _CMP_FONT_NORM
                    if fill: cell.fill = fill
            if nr and nc: _cmp_apply_border(ws,nr,nc); _cmp_auto_width(ws)
    _cmp_build_summary_sheet(wb, ordered, new_only, deleted_only, sheet_stats, old_fn, new_fn)
    buf = io.BytesIO(); wb.save(buf)
    return _cmp_finalize_xml(buf.getvalue(), wb)

def _cmp_build_sidebyside_excel(old_sheets, new_sheets, new_only, deleted_only, sheet_stats, sheet_data, old_fn, new_fn, old_raw, new_raw, plan=None) -> Optional[bytes]:
    """`plan` (_cmp_page_plan) says which pages to include; none given = every page.
    None when Changed pages only finds no page to track."""
    old_src_wb = _cmp_load_src_wb(old_raw, old_fn); new_src_wb = _cmp_load_src_wb(new_raw, new_fn)
    if plan is None:
        plan = _cmp_page_plan(old_sheets, new_sheets, new_only, deleted_only, sheet_data, old_src_wb, new_src_wb, False)
    if plan["changed_only"] and not plan["pages"]: return None
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    all_names = plan["names"]; changed_pages = plan["changed"]

    def _get_src_ws(wb_obj, sn):
        if wb_obj is None: return None
        try: return wb_obj[sn] if sn in wb_obj.sheetnames else None
        except: return None

    def _apply_sbs_dims(ws, new_src_ws, old_src_ws, nc_new, sep_col, nc_old):
        """Copy row heights and column widths from source workbooks.
        LEFT columns (1..nc_new)            → from proposed (new_src_ws)
        RIGHT columns (sep_col+1..+nc_old)  → from current  (old_src_ws), offset-mapped
        Separator column                    → fixed width 3
        """
        old_start = sep_col + 1
        # Row heights — use proposed as the primary source
        _row_src = new_src_ws or old_src_ws
        if _row_src:
            try:
                for row_idx, rd in _row_src.row_dimensions.items():
                    if rd.height is not None:
                        ws.row_dimensions[row_idx].height = rd.height
            except Exception: pass
        # LEFT side column widths from proposed
        if new_src_ws:
            try:
                for col_idx, width in list(_cmp_column_widths(new_src_ws)):
                    ws.column_dimensions[get_column_letter(col_idx)].width = width
            except Exception: pass
        # RIGHT side column widths from current (source col j → dest col old_start+j-1)
        if old_src_ws:
            try:
                for col_idx, width in list(_cmp_column_widths(old_src_ws)):
                    ws.column_dimensions[get_column_letter(old_start + col_idx - 1)].width = width
            except Exception: pass
        # Separator always narrow
        ws.column_dimensions[get_column_letter(sep_col)].width = 3

    def _finalise(ws, sep_col, src_wb, src_name, left_src=None, right_src=None):
        # Source dimensions are set by _apply_sbs_dims; only widen where a value would not fit
        _cmp_copy_merges(left_src, ws)
        _cmp_copy_merges(right_src, ws, sep_col)
        _cmp_fit_columns(ws)
        ws.sheet_view.showGridLines = False; _cmp_copy_print_settings(ws, src_wb, src_name)
        ws.page_setup.orientation = 'landscape'
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0

    index_ws = None
    for name in all_names:
        if _cmp_is_index(name):
            # not compared: rebuilt below as the index of the tracked pages
            if index_ws is None: index_ws = wb.create_sheet(title=name[:31])
            continue
        ws = wb.create_sheet(title=name[:31])
        if name in new_only:
            # New sheet: proposed (green) on LEFT, blank on RIGHT
            ws.sheet_properties.tabColor = _CMP_TAB_COLOR["new"]
            df = new_sheets.get(name, pd.DataFrame())
            if df.empty: continue
            src_ws = _get_src_ws(new_src_wb, name)
            nc_new = len(df.columns); sep_col = nc_new+1; old_start = sep_col+1
            for i, row_vals in enumerate(dataframe_to_rows(df, index=False, header=False), start=1):
                for jj, val in enumerate(row_vals, start=1):
                    c = ws.cell(i, jj); src_c = src_ws.cell(i, jj) if src_ws else None
                    _cmp_set_value(c, src_c, val); _cmp_copy_cell_style(src_c, c)
                    c.fill = _CMP_FILL_SBS_NEW_SHT
                ws.cell(i, sep_col).fill = _CMP_FILL_SBS_SEP
                for j in range(old_start, old_start+nc_new): ws.cell(i, j)
            _apply_sbs_dims(ws, src_ws, None, nc_new, sep_col, nc_new)
            _finalise(ws, sep_col, new_src_wb, name, left_src=src_ws)
        elif name in deleted_only:
            # Deleted sheet: blank on LEFT, current (red) on RIGHT
            ws.sheet_properties.tabColor = _CMP_TAB_COLOR["deleted"]
            df = old_sheets.get(name, pd.DataFrame())
            if df.empty: continue
            src_ws = _get_src_ws(old_src_wb, name)
            nc_old = len(df.columns); sep_col = nc_old+1; old_start = sep_col+1
            for i, row_vals in enumerate(dataframe_to_rows(df, index=False, header=False), start=1):
                for j in range(1, nc_old+1): ws.cell(i, j)
                ws.cell(i, sep_col).fill = _CMP_FILL_SBS_SEP
                for jj, val in enumerate(row_vals, start=old_start):
                    c = ws.cell(i, jj); src_c = src_ws.cell(i, jj - old_start + 1) if src_ws else None
                    _cmp_set_value(c, src_c, val); _cmp_copy_cell_style(src_c, c)
                    c.fill = _CMP_FILL_SBS_DEL_SHT
            _apply_sbs_dims(ws, None, src_ws, nc_old, sep_col, nc_old)
            _finalise(ws, sep_col, old_src_wb, name, right_src=src_ws)
        else:
            old_df = old_sheets.get(name, pd.DataFrame()); new_df = new_sheets.get(name, pd.DataFrame())
            if name in sheet_data: old_a, new_a, cell_status, row_status = sheet_data[name]
            else: old_a, new_a, cell_status, row_status, _ = _cmp_compare_dataframes(old_df, new_df)
            if old_a.empty and new_a.empty: continue
            nr = max(len(old_a) if not old_a.empty else 0, len(new_a) if not new_a.empty else 0)
            nc_old = len(old_a.columns) if not old_a.empty else 0
            nc_new = len(new_a.columns) if not new_a.empty else 0
            sv = sheet_stats.get(name, {})
            has_chg = (sv.get("changed_cells",0)+sv.get("added_rows",0)+sv.get("deleted_rows",0)) > 0
            ws.sheet_properties.tabColor = _CMP_TAB_COLOR["modified"] if has_chg else _CMP_TAB_COLOR["unchanged"]
            new_src_ws = _get_src_ws(new_src_wb, name)
            old_src_ws = _get_src_ws(old_src_wb, name)
            sep_col = nc_new+1; old_start = sep_col+1
            for i in range(nr):
                rs = row_status.get(i,"same")
                excel_row = i + 1
                # LEFT: NEW (proposed) — copy proposed formatting, overlay change highlights
                for j in range(nc_new):
                    val  = _cmp_cell_str(new_a.iat[i,j]) if i < len(new_a) else ""
                    cs   = cell_status.get((i,j),"same")
                    c    = ws.cell(excel_row, j+1)
                    src_c = new_src_ws.cell(excel_row, j+1) if new_src_ws else None
                    _cmp_set_value(c, src_c, val); _cmp_copy_cell_style(src_c, c)
                    if rs=="added":     c.fill = _CMP_FILL_ADDED
                    elif rs=="deleted": c.value = None
                    elif cs=="changed" and _cmp_shown_changed(old_src_ws, new_src_ws, excel_row, j+1, _cmp_cell_str(old_a.iat[i,j]), val):
                        c.fill = _CMP_FILL_SBS_CHG_NEW
                ws.cell(excel_row, sep_col).fill = _CMP_FILL_SBS_SEP
                # RIGHT: OLD (current) — copy current formatting, overlay change highlights
                for j in range(nc_old):
                    val  = _cmp_cell_str(old_a.iat[i,j]) if i < len(old_a) else ""
                    cs   = cell_status.get((i,j),"same")
                    c    = ws.cell(excel_row, old_start+j)
                    src_c = old_src_ws.cell(excel_row, j+1) if old_src_ws else None
                    _cmp_set_value(c, src_c, val); _cmp_copy_cell_style(src_c, c)
                    if new_src_ws: _cmp_adopt_fmt(c, new_src_ws.cell(excel_row, j+1))
                    if rs=="deleted":   c.fill = _CMP_FILL_DELETED
                    elif rs=="added":   c.value = None
                    elif cs=="changed" and _cmp_shown_changed(old_src_ws, new_src_ws, excel_row, j+1, val, _cmp_cell_str(new_a.iat[i,j])):
                        c.font = _cmp_font_with_strike(src_c.font if src_c else None)
            _apply_sbs_dims(ws, new_src_ws, old_src_ws, nc_new, sep_col, nc_old)
            _finalise(ws, sep_col, new_src_wb, name, left_src=new_src_ws, right_src=old_src_ws)
    if index_ws is not None:
        _cmp_build_tracked_index(wb, index_ws, all_names, new_only, deleted_only, old_sheets, new_sheets, old_src_wb, new_src_wb, changed_pages)
    wb.properties.description = f"Tracked Pages engine {_CMP_ENGINE_VERSION}, build {_CMP_ENGINE_ID}"
    buf = io.BytesIO(); wb.save(buf)
    return _cmp_finalize_xml(buf.getvalue(), wb)

def _cmp_xml_esc(s: str) -> str:
    return s.replace("&","&amp;").replace("<","&lt;").replace(">","&gt;").replace('"',"&quot;")

def _cmp_run_props(font) -> str:
    """Rich-text runs do not inherit the cell font once they carry their own
    properties, so name, size, bold and italic are repeated on each run."""
    if font is None: return ""
    xml = ""
    try:
        if font.name: xml += f'<rFont val="{_cmp_xml_esc(font.name)}"/>'
        if font.bold: xml += "<b/>"
        if font.italic: xml += "<i/>"
        if font.size: xml += f'<sz val="{float(font.size):g}"/>'
    except Exception: pass
    return xml

def _cmp_run_color(font) -> str:
    """The cell's font colour for the new-value run (the old value is always red)."""
    try:
        col = font.color if font is not None else None
        if col is None: return ""
        if col.type == "rgb" and isinstance(col.rgb, str): return f'<color rgb="{col.rgb}"/>'
        if col.type == "theme":
            tint = f' tint="{col.tint}"' if col.tint else ""
            return f'<color theme="{col.theme}"{tint}/>'
        if col.type == "indexed": return f'<color indexed="{col.indexed}"/>'
    except Exception: pass
    return ""

def _cmp_rich_xml(old_val, new_val, font=None) -> str:
    """<is> content of a tracked cell: old value struck through in red, then the new value."""
    base = _cmp_run_props(font)
    old_run = (f'<r><rPr>{base}<strike/><color rgb="FFC00000"/></rPr>'
               f'<t xml:space="preserve">{_cmp_xml_esc(old_val)}</t></r>')
    if old_val and new_val:
        props = base + _cmp_run_color(font)
        rpr = f"<rPr>{props}</rPr>" if props else ""
        return old_run + f'<r>{rpr}<t xml:space="preserve">  {_cmp_xml_esc(new_val)}</t></r>'
    if old_val: return old_run
    return f'<t xml:space="preserve">{_cmp_xml_esc(new_val or "")}</t>'

_CMP_CELL_XML = re.compile(r'<c r="([A-Z]{1,3}[0-9]+)"([^>]*?)(?:/>|>(.*?)</c>)', re.DOTALL)
# worksheet elements that come after <ignoredErrors> in the OOXML schema order
_CMP_AFTER_IGNORED = ("<smartTags", "<drawing", "<legacyDrawing", "<picture", "<oleObjects",
                      "<controls", "<webPublishItems", "<tableParts", "<extLst", "</worksheet>")

def _cmp_patch_sheet_xml(xml_text, rich, fonts, dims):
    """Write the tracked (rich text) cells in one pass over the sheet XML, and switch off
    Excel's "number stored as text" flag: struck values and codes are text on purpose."""
    if rich:
        def _sub(m):
            ref = m.group(1)
            if ref not in rich: return m.group(0)
            attrs = re.sub(r'\s+t="[^"]*"', '', m.group(2))
            ov, nv = rich[ref]
            return f'<c r="{ref}"{attrs} t="inlineStr"><is>{_cmp_rich_xml(ov, nv, fonts.get(ref))}</is></c>'
        xml_text = _CMP_CELL_XML.sub(_sub, xml_text)
    body_end = xml_text.find("</sheetData>")
    if dims and body_end >= 0 and "<ignoredErrors" not in xml_text:
        found = [p for p in (xml_text.find(tag, body_end) for tag in _CMP_AFTER_IGNORED) if p >= 0]
        if found:
            pos = min(found)
            xml_text = (xml_text[:pos] + f'<ignoredErrors><ignoredError sqref="{dims}" numberStoredAsText="1"/>'
                        '</ignoredErrors>' + xml_text[pos:])
    return xml_text

def _cmp_finalize_xml(wb_bytes, wb_obj, rich_map=None) -> bytes:
    """Post-process the saved workbook: rich-text tracked cells (openpyxl's own rich text
    would turn every string cell of the sheet into an inline string) and ignoredErrors."""
    rich_map = rich_map or {}
    sheets = {f"xl/worksheets/sheet{i}.xml": ws for i, ws in enumerate(wb_obj.worksheets, 1)}
    in_buf = io.BytesIO(wb_bytes); out_buf = io.BytesIO()
    with zipfile.ZipFile(in_buf,"r") as zin:
        with zipfile.ZipFile(out_buf,"w",compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                ws = sheets.get(item.filename)
                if ws is not None:
                    rich = rich_map.get(ws.title, {})
                    fonts = {ref: ws[ref].font for ref in rich}
                    try: dims = ws.calculate_dimension()
                    except Exception: dims = None
                    data = _cmp_patch_sheet_xml(data.decode("utf-8"), rich, fonts, dims).encode("utf-8")
                zout.writestr(item, data)
    return out_buf.getvalue()

def _cmp_build_inline_excel(old_sheets, new_sheets, new_only, deleted_only, sheet_stats, sheet_data, old_fn, new_fn, old_raw, new_raw, plan=None) -> Optional[bytes]:
    """`plan` (_cmp_page_plan) says which pages to include; none given = every page.
    None when Changed pages only finds no page to track."""
    old_src_wb = _cmp_load_src_wb(old_raw, old_fn); new_src_wb = _cmp_load_src_wb(new_raw, new_fn)
    if plan is None:
        plan = _cmp_page_plan(old_sheets, new_sheets, new_only, deleted_only, sheet_data, old_src_wb, new_src_wb, False)
    if plan["changed_only"] and not plan["pages"]: return None
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    all_names = plan["names"]; changed_pages = plan["changed"]
    rich_cells: Dict[str, Dict[str,tuple]] = {}

    def _get_src_ws(wb_obj, sn):
        if wb_obj is None: return None
        try: return wb_obj[sn] if sn in wb_obj.sheetnames else None
        except: return None

    def _finalise_inline(ws, src_wb, src_name, src_ws=None):
        if src_ws is not None: _cmp_copy_row_col_dims(src_ws, ws)
        else: _cmp_auto_width(ws)
        ws.sheet_view.showGridLines = False; _cmp_copy_print_settings(ws, src_wb, src_name)
        _cmp_copy_merges(src_ws, ws)
        widened = _cmp_fit_columns(ws, rich_cells.get(ws.title))
        pr = ws.sheet_properties.pageSetUpPr
        if widened and not (pr is not None and pr.fitToPage):
            # keep the wider columns on one printed page width
            ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
            ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0

    index_ws = None
    for name in all_names:
        if _cmp_is_index(name):
            # not compared: rebuilt below as the index of the tracked pages
            if index_ws is None: index_ws = wb.create_sheet(title=name[:31])
            continue
        ws = wb.create_sheet(title=name[:31])
        if name in new_only:
            ws.sheet_properties.tabColor = _CMP_TAB_COLOR["new"]
            df = new_sheets.get(name, pd.DataFrame())
            if df.empty: continue
            src_ws = _get_src_ws(new_src_wb, name)
            for i in range(len(df)):
                for j in range(len(df.columns)):
                    val = _cmp_cell_str(df.iat[i,j]); c = ws.cell(i+1,j+1)
                    src_c = src_ws.cell(i+1,j+1) if src_ws else None
                    _cmp_set_value(c, src_c, val); _cmp_copy_cell_style(src_c, c); c.fill = _CMP_FILL_ADDED
            _finalise_inline(ws, new_src_wb, name, src_ws)
        elif name in deleted_only:
            ws.sheet_properties.tabColor = _CMP_TAB_COLOR["deleted"]
            df = old_sheets.get(name, pd.DataFrame())
            if df.empty: continue
            src_ws = _get_src_ws(old_src_wb, name)
            for i in range(len(df)):
                for j in range(len(df.columns)):
                    val = _cmp_cell_str(df.iat[i,j]); c = ws.cell(i+1,j+1)
                    src_c = src_ws.cell(i+1,j+1) if src_ws else None
                    _cmp_set_value(c, src_c, val); _cmp_copy_cell_style(src_c, c); c.font = _cmp_font_with_strike(src_c.font if src_c else None)
            _finalise_inline(ws, old_src_wb, name, src_ws)
        else:
            old_df = old_sheets.get(name, pd.DataFrame()); new_df = new_sheets.get(name, pd.DataFrame())
            if name in sheet_data: old_a, new_a, cell_status, row_status = sheet_data[name]
            else: old_a, new_a, cell_status, row_status, _ = _cmp_compare_dataframes(old_df, new_df)
            if old_a.empty and new_a.empty: continue
            nr = max(len(old_a) if not old_a.empty else 0, len(new_a) if not new_a.empty else 0)
            nc = max(len(old_a.columns) if not old_a.empty else 0, len(new_a.columns) if not new_a.empty else 0)
            sv = sheet_stats.get(name, {})
            has_chg = (sv.get("changed_cells",0)+sv.get("added_rows",0)+sv.get("deleted_rows",0)) > 0
            ws.sheet_properties.tabColor = _CMP_TAB_COLOR["modified"] if has_chg else _CMP_TAB_COLOR["unchanged"]
            new_src_ws = _get_src_ws(new_src_wb, name); old_src_ws = _get_src_ws(old_src_wb, name)
            for i in range(nr):
                rs = row_status.get(i,"same")
                for j in range(nc):
                    cs = cell_status.get((i,j),"same")
                    old_val = _cmp_cell_str(old_a.iat[i,j]) if i < len(old_a) else ""
                    new_val = _cmp_cell_str(new_a.iat[i,j]) if i < len(new_a) else ""
                    c = ws.cell(i+1, j+1)
                    if rs=="deleted":
                        src_c = old_src_ws.cell(i+1,j+1) if old_src_ws else None
                        _cmp_set_value(c, src_c, old_val)
                        _cmp_copy_cell_style(src_c, c); c.font = _cmp_font_with_strike(src_c.font if src_c else None)
                    elif rs=="added":
                        src_c = new_src_ws.cell(i+1,j+1) if new_src_ws else None
                        _cmp_set_value(c, src_c, new_val)
                        _cmp_copy_cell_style(src_c, c); c.fill = _CMP_FILL_ADDED
                    elif cs=="changed":
                        src_c = new_src_ws.cell(i+1,j+1) if new_src_ws else None
                        old_src_c = old_src_ws.cell(i+1,j+1) if old_src_ws else None
                        # each value exactly as its page shows it: 1 with format 0.0000 -> "1.0000"
                        new_txt = _cmp_display_text(src_c, new_val)
                        old_txt = _cmp_display_text(old_src_c, old_val, _cmp_fmt_of(src_c))
                        _cmp_set_value(c, src_c, new_val); _cmp_copy_cell_style(src_c, c)
                        if old_txt and old_txt != new_txt:
                            # "old  new" is text: keep it where the number sat on the page
                            num_like = _cmp_is_number(c.value) if c.value is not None else _cmp_to_number(old_val) is not None
                            if num_like and c.alignment.horizontal in (None, "general"):
                                al = copy.copy(c.alignment); al.horizontal = "right"; c.alignment = al
                            c.value = new_txt or old_txt   # placeholder, rewritten as rich text after saving
                            rich_cells.setdefault(ws.title, {})[c.coordinate] = (old_txt, new_txt)
                        # else: newly filled, or both pages show the same text: the proposed value as is
                    else:
                        src_c = new_src_ws.cell(i+1,j+1) if new_src_ws else None
                        _cmp_set_value(c, src_c, new_val)
                        _cmp_copy_cell_style(src_c, c)
            _finalise_inline(ws, new_src_wb, name, new_src_ws)
    if index_ws is not None:
        _cmp_build_tracked_index(wb, index_ws, all_names, new_only, deleted_only, old_sheets, new_sheets, old_src_wb, new_src_wb, changed_pages)
    wb.properties.description = f"Tracked Pages engine {_CMP_ENGINE_VERSION}, build {_CMP_ENGINE_ID}"
    buf = io.BytesIO(); wb.save(buf)
    return _cmp_finalize_xml(buf.getvalue(), wb, rich_cells)

def _cmp_process_file_pair(old_f, new_f, fmt, changed_only=False):
    """(tracked pages bytes, stats). The bytes are None when there is nothing to track
    (Changed pages only and no page changed) or on an error (stats["error"])."""
    try:
        old_raw = _cmp_file_bytes(old_f); new_raw = _cmp_file_bytes(new_f)
        old_sheets = _cmp_read_excel_sheets(old_raw, old_f.name)
        new_sheets = _cmp_read_excel_sheets(new_raw, new_f.name)
        if not old_sheets or not new_sheets: return None, {"error":"Could not read one or both files"}
        old_names_s: Set[str] = set(old_sheets); new_names_s: Set[str] = set(new_sheets)
        new_only_s = new_names_s - old_names_s; deleted_only_s = old_names_s - new_names_s
        common_s = old_names_s & new_names_s
        sheet_stats_s: Dict[str,dict] = {}; sheet_data_s: Dict[str,tuple] = {}
        for sname in common_s:
            oa, na, cs, rs, stats = _cmp_compare_dataframes(old_sheets[sname], new_sheets[sname])
            sheet_stats_s[sname] = stats; sheet_data_s[sname] = (oa, na, cs, rs)
        plan = _cmp_page_plan(old_sheets, new_sheets, new_only_s, deleted_only_s, sheet_data_s,
                              _cmp_load_src_wb(old_raw, old_f.name), _cmp_load_src_wb(new_raw, new_f.name), changed_only)
        if fmt == "Side-by-Side":
            tracked = _cmp_build_sidebyside_excel(old_sheets, new_sheets, new_only_s, deleted_only_s, sheet_stats_s, sheet_data_s, old_f.name, new_f.name, old_raw, new_raw, plan)
        else:
            tracked = _cmp_build_inline_excel(old_sheets, new_sheets, new_only_s, deleted_only_s, sheet_stats_s, sheet_data_s, old_f.name, new_f.name, old_raw, new_raw, plan)
        total_chg = sum(v["changed_cells"]+v["added_rows"]+v["deleted_rows"] for v in sheet_stats_s.values())
        modified_s = sum(1 for v in sheet_stats_s.values() if v["changed_cells"]+v["added_rows"]+v["deleted_rows"] > 0)
        return tracked, {
            "error": None, "current_file": old_f.name, "proposed_file": new_f.name,
            "file_created": tracked is not None, "tracked_pages": plan["pages"] if tracked is not None else 0,
            "total_pages": plan["total"], "hidden_pages": len(plan["hidden"]) if plan["changed_only"] else 0,
            "total_sheets": len(old_names_s | new_names_s), "new_sheets": len(new_only_s),
            "deleted_sheets": len(deleted_only_s), "modified_sheets": modified_s,
            "unchanged_sheets": len(common_s) - modified_s,
            "changed_cells": sum(v["changed_cells"] for v in sheet_stats_s.values()),
            "added_rows":    sum(v["added_rows"]    for v in sheet_stats_s.values()),
            "deleted_rows":  sum(v["deleted_rows"]  for v in sheet_stats_s.values()),
            "total_changes": total_chg,
        }
    except Exception as exc:
        return None, {"error": str(exc), "current_file": old_f.name, "proposed_file": new_f.name}


# ─── TRACKED PAGES COMPARATOR — UI ────────────────────────────────────────────
if active_tool == "comparator":
    from TrackedPages.match_board import review_matches

    _tab_ind, _tab_mass = st.tabs(["📄  Individual Pages", "📁  Mass Processing"])

    # ══════════════════════════════════════════════════════════════════════════
    # TAB 1 — INDIVIDUAL PAGES
    # ══════════════════════════════════════════════════════════════════════════
    with _tab_ind:
        spacer(8)
        st.markdown('<div class="sec-label">&#128196; &nbsp;Upload Rate Page Files</div>', unsafe_allow_html=True)
        up_c1, up_c2 = st.columns(2, gap="large")
        with up_c1:
            st.markdown('<span class="cmp-upload-label">&#128194; Current Pages</span>', unsafe_allow_html=True)
            old_file = st.file_uploader("old_up", type=["xlsx","xls"], key="cmp_old_file",
                                        label_visibility="collapsed",
                                        help="The existing / current version of the rate pages")
        with up_c2:
            st.markdown('<span class="cmp-upload-label">&#128194; Proposed Pages</span>', unsafe_allow_html=True)
            new_file = st.file_uploader("new_up", type=["xlsx","xls"], key="cmp_new_file",
                                        label_visibility="collapsed",
                                        help="The proposed / updated version of the rate pages")

        spacer(8)
        st.markdown('<div class="sec-label">&#9881; &nbsp;Export Options &amp; Generate</div>', unsafe_allow_html=True)
        fmt_col, scope_col, btn_col = st.columns([1, 1.25, 1])
        with fmt_col:
            st.markdown('<p class="f-label">&#128202; &nbsp;Tracked Pages Format</p>', unsafe_allow_html=True)
            st.radio("cmp_export_fmt",
                     options=["Side-by-Side","Inline Diff"], index=1, horizontal=True,
                     label_visibility="collapsed", key="cmp_ind_fmt",
                     help="Side-by-Side: OLD on left, NEW on right.\nInline Diff: single table — changed cells show ~~old~~ new.")
        with scope_col:
            st.markdown('<p class="f-label">&#128209; &nbsp;Pages to Include</p>', unsafe_allow_html=True)
            st.radio("cmp_export_scope", options=_CMP_SCOPES, index=0, horizontal=True,
                     label_visibility="collapsed", key="cmp_ind_scope", help=_CMP_SCOPE_HELP)
        with btn_col:
            spacer(20)
            _ind_gen = st.button("⚙️  Generate Tracked Pages", type="primary",
                                 use_container_width=True, key="cmp_ind_generate_btn",
                                 disabled=not (old_file and new_file))
            st.markdown(f'<p class="f-hint" style="text-align:center;">Engine {_CMP_ENGINE_VERSION} &middot; build {_CMP_ENGINE_ID}</p>', unsafe_allow_html=True)

        if not old_file or not new_file:
            spacer(8)
            st.markdown("""
            <div class="cmp-info-box">
              <strong>How to use — Individual mode</strong>
              <ol>
                <li>Upload your <strong>Current Pages</strong> Excel on the left.</li>
                <li>Upload your <strong>Proposed Pages</strong> Excel on the right.</li>
                <li>Choose <strong>Side-by-Side</strong> or <strong>Inline Diff</strong> format.</li>
                <li>Choose the pages to include: <strong>Changed pages only</strong> (default — just the new, deleted
                    and changed pages, with an Index of those pages) or <strong>Entire rate pages</strong> (every page, full Index).</li>
                <li>Click <strong>⚙️ Generate Tracked Pages</strong>.</li>
              </ol>
              <strong>Detected changes:</strong>
              <ul>
                <li>🟢 <strong>New sheets</strong> — added in Proposed Pages</li>
                <li>🔴 <strong>Deleted sheets</strong> — removed from Current Pages</li>
                <li>🟡 <strong>Changed cells</strong> — old ↦ new value with strikethrough</li>
                <li>🟢 <strong>Added rows</strong> &nbsp;·&nbsp; 🔴 <strong>Deleted rows</strong></li>
              </ul>
            </div>""", unsafe_allow_html=True)
        else:
            _old_fid  = f"{old_file.name}:{old_file.size}"
            _new_fid  = f"{new_file.name}:{new_file.size}"
            _cur_fids = (_old_fid, _new_fid, _CMP_ENGINE_ID)   # new code -> generate again
            if st.session_state.cmp_file_ids != _cur_fids:
                st.session_state.cmp_comp_data        = None
                st.session_state.cmp_tracked_bytes    = None
                st.session_state.cmp_tracked_filename = None
                st.session_state.cmp_tracked_fmt      = None
                st.session_state.cmp_tracked_scope    = None

            if _ind_gen:
                _fmt = st.session_state.get("cmp_ind_fmt","Inline Diff")
                _scope = st.session_state.get("cmp_ind_scope", _CMP_SCOPE_CHANGED)
                ts   = datetime.now().strftime("%Y%m%d_%H%M%S")
                tracked_fname = f"{os.path.splitext(new_file.name)[0]} - Tracked Pages.xlsx"
                with st.spinner("Reading workbooks…"):
                    old_raw    = _cmp_file_bytes(old_file)
                    new_raw    = _cmp_file_bytes(new_file)
                    old_sheets = _cmp_read_excel_sheets(old_raw, old_file.name)
                    new_sheets = _cmp_read_excel_sheets(new_raw, new_file.name)
                if old_sheets and new_sheets:
                    old_names_g: Set[str] = set(old_sheets); new_names_g: Set[str] = set(new_sheets)
                    new_only_g     = new_names_g - old_names_g
                    deleted_only_g = old_names_g - new_names_g
                    common_g       = old_names_g & new_names_g
                    ordered_g: List[str] = _cmp_sheet_order(old_sheets, new_sheets)
                    with st.spinner("Computing differences…"):
                        sheet_stats_g: Dict[str,dict] = {}; sheet_data_g: Dict[str,tuple] = {}
                        for sname in common_g:
                            oa, na, cs, rs, stats = _cmp_compare_dataframes(old_sheets[sname], new_sheets[sname])
                            sheet_stats_g[sname] = stats; sheet_data_g[sname] = (oa, na, cs, rs)
                    with st.spinner("Finding the pages to include…"):
                        plan_g = _cmp_page_plan(old_sheets, new_sheets, new_only_g, deleted_only_g, sheet_data_g,
                                                _cmp_load_src_wb(old_raw, old_file.name), _cmp_load_src_wb(new_raw, new_file.name),
                                                _scope == _CMP_SCOPE_CHANGED)
                    if _fmt == "Side-by-Side":
                        with st.spinner("Generating Tracked Pages (Side-by-Side)…"):
                            tracked_bytes = _cmp_build_sidebyside_excel(old_sheets, new_sheets, new_only_g, deleted_only_g, sheet_stats_g, sheet_data_g, old_file.name, new_file.name, old_raw, new_raw, plan_g)
                    else:
                        with st.spinner("Generating Tracked Pages (Inline Diff)…"):
                            tracked_bytes = _cmp_build_inline_excel(old_sheets, new_sheets, new_only_g, deleted_only_g, sheet_stats_g, sheet_data_g, old_file.name, new_file.name, old_raw, new_raw, plan_g)
                    with st.spinner("Building highlighted summary report…"):
                        report_bytes = _cmp_build_highlighted_excel(old_sheets, new_sheets, ordered_g, new_only_g, deleted_only_g, sheet_stats_g, old_file.name, new_file.name, old_raw, new_raw)
                        report_fname = f"excel_diff_{ts}.xlsx"
                    st.session_state.cmp_comp_data = {
                        "old_sheets":old_sheets,"new_sheets":new_sheets,"ordered":ordered_g,
                        "new_only":new_only_g,"deleted_only":deleted_only_g,"common":common_g,
                        "sheet_stats":sheet_stats_g,"sheet_data":sheet_data_g,
                        "old_name":old_file.name,"new_name":new_file.name,
                        "report_bytes":report_bytes,"report_fname":report_fname,
                        "plan":plan_g,
                    }
                    st.session_state.cmp_tracked_bytes    = tracked_bytes
                    st.session_state.cmp_tracked_filename = tracked_fname
                    st.session_state.cmp_tracked_fmt      = _fmt
                    st.session_state.cmp_tracked_scope    = _scope
                    st.session_state.cmp_file_ids         = _cur_fids
                else:
                    st.error("Could not read one or both files. Please check they are valid Excel workbooks.")

            _cd = st.session_state.cmp_comp_data
            if _cd is None:
                spacer(8)
                st.info("Both files are ready. Choose a format and the pages to include, then click **⚙️ Generate Tracked Pages** to run the comparison.", icon="ℹ️")
            else:
                old_sheets   = _cd["old_sheets"];  new_sheets   = _cd["new_sheets"]
                ordered      = _cd["ordered"];     new_only     = _cd["new_only"]
                deleted_only = _cd["deleted_only"]; common       = _cd["common"]
                sheet_stats  = _cd["sheet_stats"]; sheet_data   = _cd["sheet_data"]
                old_names    = set(old_sheets);    new_names    = set(new_sheets)

                total_changes  = sum(v["changed_cells"]+v["added_rows"]+v["deleted_rows"] for v in sheet_stats.values())
                modified_count = sum(1 for v in sheet_stats.values() if v["changed_cells"]+v["added_rows"]+v["deleted_rows"] > 0)
                total_sheets_seen = len(old_names | new_names)

                spacer(12)
                st.markdown('<div class="sec-label">&#128200; &nbsp;Comparison Summary</div>', unsafe_allow_html=True)
                st.markdown(f"""
                <div class="cmp-metric-grid">
                  <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:var(--nw-deep)">{total_sheets_seen}</div><div class="cmp-metric-label">Total Sheets</div></div>
                  <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:#10b981">{len(new_only)}</div><div class="cmp-metric-label">Added Sheets</div></div>
                  <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:#ef4444">{len(deleted_only)}</div><div class="cmp-metric-label">Deleted Sheets</div></div>
                  <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:var(--gold)">{modified_count}</div><div class="cmp-metric-label">Modified Sheets</div></div>
                  <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:var(--muted)">{len(common) - modified_count}</div><div class="cmp-metric-label">Unchanged Sheets</div></div>
                  <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:#dc2626">{total_changes:,}</div><div class="cmp-metric-label">Total Changes</div></div>
                </div>""", unsafe_allow_html=True)

                spacer(6)
                st.markdown('<div class="sec-label">&#128204; &nbsp;Sheet Overview</div>', unsafe_allow_html=True)
                st.markdown("""<div class="cmp-legend">
                  <div class="cmp-legend-item"><div class="cmp-legend-dot" style="background:#10b981"></div>New sheet</div>
                  <div class="cmp-legend-item"><div class="cmp-legend-dot" style="background:#ef4444"></div>Deleted sheet</div>
                  <div class="cmp-legend-item"><div class="cmp-legend-dot" style="background:#f59e0b"></div>Modified sheet</div>
                  <div class="cmp-legend-item"><div class="cmp-legend-dot" style="background:#A8C4E8"></div>Unchanged sheet</div>
                </div>""", unsafe_allow_html=True)
                pills_html = ['<div class="cmp-pills">']
                for sname in ordered:
                    if sname in new_only:       cls, icon = "cmp-pill cmp-pill-new", "＋"
                    elif sname in deleted_only: cls, icon = "cmp-pill cmp-pill-deleted", "−"
                    else:
                        sv = sheet_stats.get(sname, {})
                        has_chg = sv.get("changed_cells",0)+sv.get("added_rows",0)+sv.get("deleted_rows",0) > 0
                        cls = "cmp-pill cmp-pill-modified" if has_chg else "cmp-pill cmp-pill-unchanged"
                        icon = "~" if has_chg else "✓"
                    pills_html.append(f'<span class="{cls}">{_cmp_esc(f"{icon} {sname}")}</span>')
                pills_html.append("</div>")
                st.markdown("".join(pills_html), unsafe_allow_html=True)

                spacer(4)
                st.markdown('<div class="sec-label">&#128269; &nbsp;Sheet-by-Sheet Analysis</div>', unsafe_allow_html=True)
                tab_labels: List[str] = []
                for sname in ordered:
                    if sname in new_only:       tab_labels.append(f"🟢 {sname}")
                    elif sname in deleted_only: tab_labels.append(f"🔴 {sname}")
                    else:
                        sv = sheet_stats.get(sname, {})
                        has_chg = sv.get("changed_cells",0)+sv.get("added_rows",0)+sv.get("deleted_rows",0) > 0
                        tab_labels.append(f"🟡 {sname}" if has_chg else f"⚪ {sname}")
                sheet_tabs = st.tabs(tab_labels)
                for sname, stab in zip(ordered, sheet_tabs):
                    with stab:
                        if sname in new_only:
                            st.success(f"**'{sname}'** is a **new sheet** — exists only in Proposed Pages.")
                            df = new_sheets[sname]; st.caption(f"{len(df):,} rows × {len(df.columns):,} columns")
                            st.dataframe(df, use_container_width=True, height=360, hide_index=True)
                        elif sname in deleted_only:
                            st.error(f"**'{sname}'** was **deleted** — exists only in Current Pages.")
                            df = old_sheets[sname]; st.caption(f"{len(df):,} rows × {len(df.columns):,} columns")
                            st.dataframe(df, use_container_width=True, height=360, hide_index=True)
                        else:
                            old_a, new_a, cell_status, row_status = sheet_data[sname]
                            sv = sheet_stats[sname]
                            has_chg = sv["changed_cells"]+sv["added_rows"]+sv["deleted_rows"] > 0
                            if not has_chg:
                                st.info(f"✅ No changes detected in **'{sname}'**.")
                                st.dataframe(new_sheets[sname], use_container_width=True, height=300, hide_index=True)
                            else:
                                m1,m2,m3,m4 = st.columns(4)
                                m1.metric("Rows compared", f"{sv['total_rows']:,}")
                                m2.metric("Added rows",    sv["added_rows"],   delta=f"+{sv['added_rows']}"   if sv["added_rows"]   else None)
                                m3.metric("Deleted rows",  sv["deleted_rows"], delta=f"-{sv['deleted_rows']}" if sv["deleted_rows"] else None, delta_color="inverse")
                                m4.metric("Changed cells", f"{sv['changed_cells']:,}")
                                st.markdown("""<div class="cmp-legend" style="margin-top:10px">
                                  <div class="cmp-legend-item"><div class="cmp-legend-dot" style="background:#FFFBEB;border:1.5px solid #f59e0b"></div>Changed cell</div>
                                  <div class="cmp-legend-item"><div class="cmp-legend-dot" style="background:#ecfdf5;border:1.5px solid #10b981"></div>Added row</div>
                                  <div class="cmp-legend-item"><div class="cmp-legend-dot" style="background:#fef2f2;border:1.5px solid #ef4444"></div>Deleted row</div>
                                </div>""", unsafe_allow_html=True)
                                st.markdown(_cmp_render_diff_table(old_a, new_a, cell_status, row_status), unsafe_allow_html=True)

                spacer(12)
                st.markdown('<div class="sec-label">&#128190; &nbsp;Export</div>', unsafe_allow_html=True)
                _tfmt   = st.session_state.cmp_tracked_fmt or "Inline Diff"
                _tscope = st.session_state.cmp_tracked_scope or _CMP_SCOPE_CHANGED
                _plan   = _cd.get("plan")
                if (st.session_state.get("cmp_ind_fmt", _tfmt) != _tfmt
                        or st.session_state.get("cmp_ind_scope", _tscope) != _tscope):
                    st.warning(f"These results were made with **{_tfmt}** · **{_tscope}**. Click "
                               "**⚙️ Generate Tracked Pages** again to use the options now selected above.", icon="⚠️")
                if _plan:
                    st.markdown(f'<p style="font-size:12.5px;color:var(--text);margin:2px 0 10px;">&#128209; &nbsp;'
                                f'Tracked Pages hold &mdash; {_cmp_plan_summary(_plan)}</p>', unsafe_allow_html=True)
                exp_c1, exp_c2 = st.columns(2)
                with exp_c1:
                    if st.session_state.cmp_tracked_bytes:
                        st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                        st.download_button(
                            label=f"📋 Download Tracked Pages — {_tfmt} · "
                                  + ("Changed Pages" if _tscope == _CMP_SCOPE_CHANGED else "All Pages"),
                            data=st.session_state.cmp_tracked_bytes,
                            file_name=st.session_state.cmp_tracked_filename,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True, type="primary",
                        )
                        st.markdown('</div>', unsafe_allow_html=True)
                    else:
                        st.info("No page was added or deleted, and no page shows a changed value, so there are "
                                "no tracked pages to create. To get every page anyway, choose "
                                f"**{_CMP_SCOPE_ALL}** and click **⚙️ Generate Tracked Pages** again.", icon="ℹ️")
                with exp_c2:
                    st.download_button(
                        label="📥 Download Highlighted Summary",
                        data=_cd["report_bytes"], file_name=_cd["report_fname"],
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        help="Colour-coded sheet tabs and highlighted cells. Always covers every sheet, "
                             "whichever Pages to Include option is chosen.",
                    )

        spacer(24)
        st.markdown('<div style="padding-top:14px;border-top:1px solid var(--border);"><p style="font-size:10px;color:#8892A4;letter-spacing:0.8px;text-transform:uppercase;text-align:center;margin:0;line-height:1.9;">Nationwide Insurance &nbsp;&middot;&nbsp; BA Analytics Division<br>Internal Use Only</p></div>', unsafe_allow_html=True)

    # ══════════════════════════════════════════════════════════════════════════
    # TAB 2 — MASS PROCESSING
    # ══════════════════════════════════════════════════════════════════════════
    with _tab_mass:
        spacer(8)
        st.markdown('<div class="sec-label">&#128196; &nbsp;Upload Rate Page Files — Batch</div>', unsafe_allow_html=True)
        mc1, mc2 = st.columns(2, gap="large")
        with mc1:
            st.markdown('<span class="cmp-upload-label">&#128194; Current Pages</span>', unsafe_allow_html=True)
            mass_cur = st.file_uploader("mass_cur", type=["xlsx","xls"], accept_multiple_files=True,
                                        key="cmp_mass_cur", label_visibility="collapsed",
                                        help="Select multiple files — hold Ctrl and click, or Ctrl+A to select all")
            if mass_cur: st.caption(f"✅ {len(mass_cur)} file(s) selected")
        with mc2:
            st.markdown('<span class="cmp-upload-label">&#128194; Proposed Pages</span>', unsafe_allow_html=True)
            mass_prop = st.file_uploader("mass_prop", type=["xlsx","xls"], accept_multiple_files=True,
                                         key="cmp_mass_prop", label_visibility="collapsed",
                                         help="Select multiple files — hold Ctrl and click, or Ctrl+A to select all")
            if mass_prop: st.caption(f"✅ {len(mass_prop)} file(s) selected")

        # Pairs by the closest name, and the board to correct them (TrackedPages/)
        _matches = matched_pairs = None
        if mass_cur and mass_prop:
            spacer(8)
            st.markdown('<div class="sec-label">&#128279; &nbsp;Review File Matches</div>', unsafe_allow_html=True)
            _matches = review_matches(mass_cur, mass_prop, key="cmp_mass_board")
            matched_pairs = _matches.pairs

        spacer(8)
        st.markdown('<div class="sec-label">&#9881; &nbsp;Output &amp; Format</div>', unsafe_allow_html=True)
        st.markdown('<p class="f-label">&#128193; &nbsp;Output Save Location</p>', unsafe_allow_html=True)
        st.markdown('<p class="f-hint">Files will be saved to a <code>Tracked Pages</code> subfolder here.</p>', unsafe_allow_html=True)

        if "_cmp_mass_path_pending" in st.session_state:
            st.session_state.cmp_mass_output_path = st.session_state.pop("_cmp_mass_path_pending")

        path_col, browse_col = st.columns([4,1])
        with path_col:
            st.text_input("cmp_mass_path_input", label_visibility="collapsed",
                          placeholder="Paste a folder path or click Browse",
                          key="cmp_mass_output_path")
        with browse_col:
            if st.button("Browse", key="cmp_mass_browse_btn", use_container_width=True):
                _picked = browse_folder()
                if _picked:
                    st.session_state["_cmp_mass_path_pending"] = _picked
                    st.rerun()

        _raw_mass_path = st.session_state.cmp_mass_output_path.strip().strip('"').strip("'")
        if _raw_mass_path:
            _mass_resolved = os.path.join(_raw_mass_path, "Tracked Pages")
            if os.path.isdir(_raw_mass_path):
                st.markdown(f'<p class="f-ok">&#10003; &nbsp;Files will be saved to: <code>{_mass_resolved}</code></p>', unsafe_allow_html=True)
            else:
                st.markdown(f'<p class="f-hint">&#9888; Folder not found — will be created on Generate.</p>', unsafe_allow_html=True)
        else:
            _mass_resolved = None
            st.markdown('<p class="f-hint">No location set — files available as ZIP download only.</p>', unsafe_allow_html=True)

        spacer(4)
        mfmt_col, mscope_col, mbtn_col = st.columns([1, 1.25, 1])
        with mfmt_col:
            st.markdown('<p class="f-label">&#128202; &nbsp;Tracked Pages Format</p>', unsafe_allow_html=True)
            st.radio("cmp_mass_fmt_sel", options=["Side-by-Side","Inline Diff"], index=1, horizontal=True,
                     label_visibility="collapsed", key="cmp_mass_fmt_radio")
        with mscope_col:
            st.markdown('<p class="f-label">&#128209; &nbsp;Pages to Include</p>', unsafe_allow_html=True)
            st.radio("cmp_mass_scope_sel", options=_CMP_SCOPES, index=0, horizontal=True,
                     label_visibility="collapsed", key="cmp_mass_scope_radio", help=_CMP_SCOPE_HELP)
        with mbtn_col:
            spacer(20)
            _mass_gen = st.button("⚙️  Generate All Tracked Pages", type="primary",
                                  use_container_width=True, key="cmp_mass_generate_btn",
                                  disabled=not matched_pairs)
            st.markdown(f'<p class="f-hint" style="text-align:center;">Engine {_CMP_ENGINE_VERSION} &middot; build {_CMP_ENGINE_ID}</p>', unsafe_allow_html=True)

        if not mass_cur or not mass_prop:
            spacer(8)
            st.markdown("""
            <div class="cmp-info-box">
              <strong>How to use — Mass Processing mode</strong>
              <ol>
                <li>Click <em>Current Pages</em> and select all current Excel files at once (hold <strong>Ctrl</strong> or <strong>Ctrl+A</strong>).</li>
                <li>Do the same for <em>Proposed Pages</em>.</li>
                <li>Each current file is matched to the proposed file with the <strong>closest name</strong>. The names do not need
                    to follow any format: <em>KS 04-01-2026 BOP Retail Rate Pages</em> matches <em>Kansas_Businessowners-Retail_v2</em>.</li>
                <li>Check the matches under <strong>Review File Matches</strong>. If one is wrong, <strong>drag the file</strong> onto the row where it belongs.</li>
                <li>Set an <strong>Output Save Location</strong> (optional) — files are also available as a ZIP download.</li>
                <li>Choose the pages to include: <strong>Changed pages only</strong> (default — just the new, deleted
                    and changed pages, with an Index of those pages) or <strong>Entire rate pages</strong> (every page, full Index).</li>
                <li>Click <strong>⚙️ Generate All Tracked Pages</strong>.</li>
              </ol>
              <strong>Output naming:</strong> each file is named after the Proposed Pages file with <em>" - TRACKED PAGES"</em> appended.
              With <strong>Changed pages only</strong>, a file pair where no page changed gets no file.
            </div>""", unsafe_allow_html=True)
        else:
            _mass_cur_fid  = "|".join(sorted(f"{f.name}:{f.size}" for f in mass_cur))
            _mass_prop_fid = "|".join(sorted(f"{f.name}:{f.size}" for f in mass_prop))
            _mass_fids     = (_mass_cur_fid, _mass_prop_fid, _CMP_ENGINE_ID)   # new code -> generate again
            if st.session_state.cmp_mass_file_ids != _mass_fids:
                st.session_state.cmp_mass_results   = None
                st.session_state.cmp_mass_zip_bytes = None
                st.session_state.cmp_mass_fmt       = None
                st.session_state.cmp_mass_scope     = None

            if not matched_pairs:
                spacer(8)
                st.warning("No files are paired yet. Under **Review File Matches**, drag a file onto the row of the "
                           "file it should be compared with.", icon="⚠️")
            else:
                if _mass_gen:
                    _mfmt   = st.session_state.get("cmp_mass_fmt_radio","Inline Diff")
                    _mscope = st.session_state.get("cmp_mass_scope_radio", _CMP_SCOPE_CHANGED)
                    ts    = datetime.now().strftime("%Y%m%d_%H%M%S")
                    _disk_dir: Optional[str] = None
                    if _raw_mass_path:
                        _disk_dir = os.path.join(_raw_mass_path, "Tracked Pages")
                        try: os.makedirs(_disk_dir, exist_ok=True)
                        except Exception as _me: st.error(f"Could not create output folder: {_me}"); _disk_dir = None

                    mass_results_list = []; zip_buf = io.BytesIO(); total_pairs = len(matched_pairs); n_written = 0
                    _used_names: Set[str] = set()
                    with st.status(f"&#9881; Generating {total_pairs} Tracked Page(s)…", expanded=True) as _status:
                        prog = st.progress(0, text="Initialising…")
                        with zipfile.ZipFile(zip_buf,"w",compression=zipfile.ZIP_DEFLATED) as zf:
                            for idx, (cur_f, prop_f) in enumerate(matched_pairs):
                                st.write(f"**[{idx+1}/{total_pairs}]** Processing `{prop_f.name}`…")
                                prog.progress(idx/total_pairs, text=f"Processing {idx+1} of {total_pairs}: {prop_f.name}")
                                tracked_bytes, stats = _cmp_process_file_pair(cur_f, prop_f, _mfmt, _mscope == _CMP_SCOPE_CHANGED)
                                mass_results_list.append(stats)
                                if tracked_bytes:
                                    stem = os.path.splitext(prop_f.name)[0]
                                    out_fname = f"{stem} - TRACKED PAGES.xlsx"; _copy_no = 2
                                    while out_fname.lower() in _used_names:     # two proposed files with the same name
                                        out_fname = f"{stem} ({_copy_no}) - TRACKED PAGES.xlsx"; _copy_no += 1
                                    _used_names.add(out_fname.lower())
                                    zf.writestr(out_fname, tracked_bytes); n_written += 1
                                    if _disk_dir:
                                        try:
                                            with open(os.path.join(_disk_dir, out_fname),"wb") as fh:
                                                fh.write(tracked_bytes)
                                        except Exception as _we: stats["save_error"] = str(_we)
                                elif not stats.get("error"):
                                    st.write("&nbsp;&nbsp;&nbsp;&nbsp;↳ No page changed — no file created.")
                        prog.progress(1.0, text=f"✅ Done — {total_pairs} file(s) processed.")
                        _status.update(label=f"✅ Complete — {total_pairs} file(s) processed.", state="complete", expanded=False)

                    st.session_state.cmp_mass_results   = mass_results_list
                    st.session_state.cmp_mass_zip_bytes = zip_buf.getvalue() if n_written else None
                    st.session_state.cmp_mass_fmt       = _mfmt
                    st.session_state.cmp_mass_scope     = _mscope
                    st.session_state.cmp_mass_file_ids  = _mass_fids
                    st.session_state.cmp_mass_pairs_key = _matches.key
                    st.session_state.cmp_mass_save_dir  = _disk_dir

                _mr = st.session_state.cmp_mass_results
                if _mr is None:
                    spacer(8)
                    _n_left = len(_matches.unpaired_current) + len(_matches.unpaired_proposed)
                    st.info(f"**{len(matched_pairs)} pair(s)** ready"
                            + (f", and {_n_left} file(s) not paired will be skipped" if _n_left else "")
                            + ". Choose a format and the pages to include, then click **⚙️ Generate All Tracked Pages** to start.", icon="ℹ️")
                else:
                    ok_results  = [r for r in _mr if not r.get("error")]
                    err_results = [r for r in _mr if r.get("error")]
                    created     = [r for r in ok_results if r.get("file_created")]
                    total_files_proc = len(ok_results)
                    total_chg_across = sum(r["total_changes"]   for r in ok_results)
                    total_cell_across= sum(r["changed_cells"]   for r in ok_results)
                    total_add_across = sum(r["added_rows"]      for r in ok_results)
                    total_del_across = sum(r["deleted_rows"]    for r in ok_results)
                    # a new or deleted sheet is a change too
                    files_with_chg   = sum(1 for r in ok_results if r["total_changes"] or r["new_sheets"] or r["deleted_sheets"])
                    files_no_chg     = total_files_proc - files_with_chg
                    _mfmt_label   = st.session_state.cmp_mass_fmt or "Inline Diff"
                    _mscope_label = st.session_state.cmp_mass_scope or _CMP_SCOPE_CHANGED

                    spacer(12)
                    st.markdown('<div class="sec-label">&#128200; &nbsp;Batch Summary</div>', unsafe_allow_html=True)
                    if st.session_state.cmp_mass_pairs_key != _matches.key:
                        st.warning("The file matches were changed after these results were made. Click "
                                   "**⚙️ Generate All Tracked Pages** again to use the matches now shown above.", icon="⚠️")
                    if (st.session_state.get("cmp_mass_fmt_radio", _mfmt_label) != _mfmt_label
                            or st.session_state.get("cmp_mass_scope_radio", _mscope_label) != _mscope_label):
                        st.warning(f"These results were made with **{_mfmt_label}** · **{_mscope_label}**. Click "
                                   "**⚙️ Generate All Tracked Pages** again to use the options now selected above.", icon="⚠️")
                    st.markdown(f"""
                    <div class="cmp-metric-grid">
                      <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:var(--nw-deep)">{total_files_proc}</div><div class="cmp-metric-label">Files Processed</div></div>
                      <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:var(--nw-blue)">{len(created)}</div><div class="cmp-metric-label">Tracked Files Created</div></div>
                      <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:var(--gold)">{files_with_chg}</div><div class="cmp-metric-label">Files With Changes</div></div>
                      <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:#10b981">{files_no_chg}</div><div class="cmp-metric-label">Files Unchanged</div></div>
                      <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:#dc2626">{total_chg_across:,}</div><div class="cmp-metric-label">Total Changes</div></div>
                      <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:var(--nw-blue)">{total_cell_across:,}</div><div class="cmp-metric-label">Changed Cells</div></div>
                      <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:#10b981">{total_add_across:,}</div><div class="cmp-metric-label">Added Rows</div></div>
                      <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:#ef4444">{total_del_across:,}</div><div class="cmp-metric-label">Deleted Rows</div></div>
                      <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:#ef4444">{len(err_results)}</div><div class="cmp-metric-label">Errors</div></div>
                    </div>""", unsafe_allow_html=True)

                    spacer(8)
                    st.markdown('<div class="sec-label">&#128203; &nbsp;Per-File Results</div>', unsafe_allow_html=True)
                    tbl_rows = []
                    for r in _mr:
                        if r.get("error"):
                            tbl_rows.append({"Current File":r.get("current_file","—"),"Proposed File":r.get("proposed_file","—"),"Status":f"❌ Error: {r['error']}","Pages in File":"—","Sheets":"—","New":"—","Deleted":"—","Modified":"—","Changed Cells":"—","Added Rows":"—","Deleted Rows":"—"})
                        else:
                            bits = []
                            if r["total_changes"]:  bits.append(f"{r['total_changes']:,} changes")
                            if r["new_sheets"]:     bits.append(f"{r['new_sheets']} new sheet" + ("s" if r["new_sheets"] != 1 else ""))
                            if r["deleted_sheets"]: bits.append(f"{r['deleted_sheets']} deleted sheet" + ("s" if r["deleted_sheets"] != 1 else ""))
                            status = ("🟡 " + ", ".join(bits)) if bits else "✅ No changes"
                            pages_in = (f"{r['tracked_pages']:,} of {r['total_pages']:,}" if r.get("file_created")
                                        else "None — no file created")
                            tbl_rows.append({"Current File":r["current_file"],"Proposed File":r["proposed_file"],"Status":status,"Pages in File":pages_in,"Sheets":r["total_sheets"],"New":r["new_sheets"],"Deleted":r["deleted_sheets"],"Modified":r["modified_sheets"],"Changed Cells":r["changed_cells"],"Added Rows":r["added_rows"],"Deleted Rows":r["deleted_rows"]})
                    st.dataframe(pd.DataFrame(tbl_rows), use_container_width=True, hide_index=True, height=min(400, 60+38*len(tbl_rows)))
                    if err_results:
                        st.error(f"{len(err_results)} file(s) failed — see Status column above.")
                    _n_nofile = sum(1 for r in ok_results if not r.get("file_created"))
                    _notes = []
                    if _mscope_label == _CMP_SCOPE_CHANGED:
                        _notes.append(f"<strong>{_CMP_SCOPE_CHANGED}</strong>: each file holds just its new, deleted and changed pages, "
                                      "and an Index of those pages.")
                        if _n_nofile:
                            _notes.append(f"{_n_nofile} file pair(s) had no page that changed, so no file was created for "
                                          f"{'it' if _n_nofile == 1 else 'them'}.")
                        if sum(r.get("hidden_pages", 0) for r in ok_results):
                            _notes.append("Pages whose values differ only where the page does not show it (beyond the decimal "
                                          "places displayed) are not included.")
                    else:
                        _notes.append(f"<strong>{_CMP_SCOPE_ALL}</strong>: each file holds every page and the full Index.")
                    st.markdown(f'<p style="font-size:12.5px;color:var(--text);margin:6px 0 0;">&#128209; &nbsp;{" ".join(_notes)}</p>',
                                unsafe_allow_html=True)

                    spacer(8)
                    st.markdown('<div class="sec-label">&#128190; &nbsp;Output</div>', unsafe_allow_html=True)
                    _saved_dir = st.session_state.cmp_mass_save_dir
                    save_errors = [r for r in created if r.get("save_error")]
                    if not created:
                        if ok_results and _mscope_label == _CMP_SCOPE_CHANGED:
                            st.info("No file pair had a page that was added, deleted or shows a changed value, so no tracked "
                                    f"pages were created. To get every page anyway, choose **{_CMP_SCOPE_ALL}** and click "
                                    "**⚙️ Generate All Tracked Pages** again.", icon="ℹ️")
                    elif _saved_dir:
                        saved_count = len(created) - len(save_errors)
                        if saved_count: st.success(f"**{saved_count} file(s) saved** to `{_saved_dir}`", icon="✅")
                        if save_errors:
                            # usually the old tracked page is still open in Excel, which locks the file
                            st.warning(f"**{len(save_errors)} file(s) were NOT saved** to `{_saved_dir}`, so the old copy "
                                       "is still there. This usually means the file is open in Excel: close it and click "
                                       "**Generate All Tracked Pages** again, or use the ZIP download below.", icon="⚠️")
                            for r in save_errors:
                                st.markdown(f"• `{r.get('proposed_file','?')}` — {r['save_error']}")
                    else:
                        st.info("No save location was set — files available as ZIP download only.", icon="ℹ️")

                    if st.session_state.cmp_mass_zip_bytes:
                        st.markdown('<div class="btn-ready">', unsafe_allow_html=True)
                        st.download_button(
                            label=f"📦 Download All Tracked Pages (ZIP) — {_mfmt_label} · "
                                  + ("Changed Pages" if _mscope_label == _CMP_SCOPE_CHANGED else "All Pages"),
                            data=st.session_state.cmp_mass_zip_bytes,
                            file_name=f"tracked_pages_batch_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip",
                            mime="application/zip", use_container_width=True, type="primary",
                        )
                        st.markdown('</div>', unsafe_allow_html=True)

        spacer(24)
        st.markdown('<div style="padding-top:14px;border-top:1px solid var(--border);"><p style="font-size:10px;color:#8892A4;letter-spacing:0.8px;text-transform:uppercase;text-align:center;margin:0;line-height:1.9;">Nationwide Insurance &nbsp;&middot;&nbsp; BA Analytics Division<br>Internal Use Only</p></div>', unsafe_allow_html=True)


# ─── EXCEL TO PDF — helper functions ──────────────────────────────────────────
# Converts any number of workbooks with the export the rate pages already use
# (BA.BApagebreaks.export_to_pdf: Excel's own print engine, so every page break,
# fit-to-page, print area, header and footer is honoured; the Index sheet is left
# out; then the PDF is compressed (accessibility tag tree dropped, streams
# recompressed): about 5x smaller with the same text and look).
_PDF_EXTS           = (".xlsx", ".xlsm", ".xls")
_PDF_DEST_SAME      = "Same folder as each Excel file"
_PDF_DEST_CHOOSE    = "One folder I choose"
_PDF_EXISTS_REPLACE = "Replace it"
_PDF_EXISTS_KEEP    = "Keep both (add a number to the new one)"
_PDF_EXISTS_SKIP    = "Skip that file"
_PDF_CONVERT        = ("new", "replace")             # plan actions that make a PDF
_PDF_BAD_NAME       = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_PDF_TK = ("import json, tkinter as tk; from tkinter import filedialog; "
           "root = tk.Tk(); root.withdraw(); root.wm_attributes('-topmost', True); ")
# Option widgets and their defaults. Streamlit drops a key-bound widget's value
# once the widget is not drawn (another page, or a box only shown for one choice),
# so _pdf_keep_all mirrors them into plain keys and puts them back.
_PDF_KEEP = {
    "pdf_recursive": False, "pdf_dest_mode": _PDF_DEST_SAME, "pdf_out_dir": "",
    "pdf_use_sub": False, "pdf_sub_name": "PDFs", "pdf_exists": _PDF_EXISTS_REPLACE,
    "pdf_max_mb": None, "pdf_exclude": "",
}

def _pdf_keep_all(save=False, force=()):
    """save=True: remember every option. Otherwise put back the ones that are missing, and
    those in `force` (widgets not drawn on the last run: Streamlit can keep such a key but
    reset its value, so it is always put back)."""
    for key, default in _PDF_KEEP.items():
        if save:
            st.session_state["_keep_" + key] = st.session_state.get(key, default)
        elif key in force or key not in st.session_state:
            st.session_state[key] = st.session_state.get("_keep_" + key, default)

def _pdf_dialog(code: str) -> str:
    """Run a tkinter dialog in its own process and return what it printed (tkinter in
    the Streamlit thread crashes the server on Windows, see browse_folder)."""
    try:
        res = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, timeout=900)
        return res.stdout.strip()
    except Exception:
        return ""

def _pdf_pick_files(initialdir="") -> List[str]:
    """Windows file picker, several files at once. Full paths; [] if cancelled."""
    out = _pdf_dialog(_PDF_TK + "p = filedialog.askopenfilenames(title='Select the Excel files to convert to PDF', "
                      f"initialdir={initialdir or ''!r}, "
                      "filetypes=[('Excel workbooks', '*.xlsx *.xlsm *.xls'), ('All files', '*.*')]); "
                      "print(json.dumps(list(p)), end='')")
    try: return [str(p) for p in json.loads(out)] if out else []
    except Exception: return []

def _pdf_pick_folder(title, initialdir="") -> Optional[str]:
    """Windows folder picker. Full path; None if cancelled."""
    out = _pdf_dialog(_PDF_TK + f"print(json.dumps(filedialog.askdirectory(title={title!r}, "
                      f"initialdir={initialdir or ''!r}) or ''), end='')")
    try: return (json.loads(out) or None) if out else None
    except Exception: return None

def _pdf_is_excel(path) -> bool:
    name = os.path.basename(path)
    return name.lower().endswith(_PDF_EXTS) and not name.startswith("~$")   # ~$ = Excel's lock file

def _pdf_scan_folder(folder, recursive) -> List[str]:
    """The Excel workbooks in a folder (and its subfolders), sorted by name."""
    if not recursive:
        return [os.path.join(folder, n) for n in sorted(os.listdir(folder), key=str.lower)
                if _pdf_is_excel(n) and os.path.isfile(os.path.join(folder, n))]
    found = []
    for root, dirs, names in os.walk(folder):
        dirs.sort(key=str.lower)
        found += [os.path.join(root, n) for n in sorted(names, key=str.lower) if _pdf_is_excel(n)]
    return found

def _pdf_add_paths(paths, recursive=False):
    """Add Excel files, and the Excel files in any folders, to the list (never twice),
    and leave a one-line notice of what happened."""
    files = st.session_state.pdf_files
    have = {os.path.normcase(f["path"]) for f in files}
    added = dup = 0
    not_excel: List[str] = []; missing: List[str] = []; empty: List[str] = []
    for raw in paths:
        p = str(raw).strip().strip('"').strip("'").strip()
        if not p: continue
        p = os.path.abspath(os.path.expandvars(p))
        if os.path.isdir(p):
            try: found = _pdf_scan_folder(p, recursive)
            except OSError: missing.append(p); continue
            if not found: empty.append(p)
        elif os.path.isfile(p):
            if not _pdf_is_excel(p): not_excel.append(os.path.basename(p)); continue
            found = [p]
        else:
            missing.append(p); continue
        for f in found:
            key = os.path.normcase(os.path.abspath(f))
            if key in have: dup += 1; continue
            have.add(key); files.append({"path": os.path.abspath(f), "include": True}); added += 1
    if added: st.session_state.pdf_last_dir = os.path.dirname(files[-1]["path"])
    st.session_state.pdf_tbl_ver += 1
    msg = []
    if added: msg.append(f"Added {_cmp_plural(added, 'Excel file')}.")
    if dup: msg.append(f"{_cmp_plural(dup, 'file')} {'was' if dup == 1 else 'were'} already in the list.")
    if not_excel:
        msg.append("Not an Excel workbook (.xlsx, .xlsm, .xls), so not added: "
                   + ", ".join(not_excel[:5]) + (" …" if len(not_excel) > 5 else "") + ".")
    if empty:
        msg.append("No Excel files in " + ", ".join(empty[:3]) + (" …" if len(empty) > 3 else "")
                   + ("." if recursive else " (tick Include subfolders to look inside its subfolders)."))
    if missing: msg.append("Not found: " + ", ".join(missing[:3]) + (" …" if len(missing) > 3 else "") + ".")
    if msg:
        problem = bool(not_excel or empty or missing)
        kind = ("success" if not problem else "info") if added else ("warning" if problem else "info")
        st.session_state.pdf_notice = (kind, " ".join(msg))

# Button actions run as on_click callbacks, before the page is drawn: a st.rerun() part
# way down the page would end the run before the option widgets below are drawn, and
# Streamlit then resets them.
def _pdf_table_edited(key):
    """A Convert box was ticked or unticked in the file table."""
    edits = (st.session_state.get(key) or {}).get("edited_rows") or {}
    files = st.session_state.pdf_files
    for i, change in edits.items():
        i = int(i)
        if "Convert" in change and 0 <= i < len(files):
            files[i]["include"] = bool(change["Convert"])
    st.session_state.pdf_tbl_ver += 1        # redraw the table from the list

def _pdf_cb_add_files():
    picked = _pdf_pick_files(st.session_state.pdf_last_dir)
    if picked: _pdf_add_paths(picked)

def _pdf_cb_add_folder():
    folder = _pdf_pick_folder("Select a folder of Excel files", st.session_state.pdf_last_dir)
    if folder:
        _pdf_add_paths([folder], st.session_state.get("pdf_recursive", False))
        st.session_state.pdf_last_dir = folder

def _pdf_cb_paste():
    lines = [l for l in (st.session_state.get("pdf_paste") or "").splitlines() if l.strip()]
    if lines:
        _pdf_add_paths(lines, st.session_state.get("pdf_recursive", False))
        st.session_state.pdf_paste = ""

def _pdf_cb_tick(include):
    for f in st.session_state.pdf_files: f["include"] = include
    st.session_state.pdf_tbl_ver += 1

def _pdf_cb_remove_unticked():
    st.session_state.pdf_files = [f for f in st.session_state.pdf_files if f["include"]]
    st.session_state.pdf_tbl_ver += 1

def _pdf_cb_clear():
    st.session_state.pdf_files = []
    st.session_state.pdf_tbl_ver += 1

def _pdf_cb_browse_out():
    start = (st.session_state.get("pdf_out_dir") or "").strip().strip('"') or st.session_state.pdf_last_dir
    picked = _pdf_pick_folder("Select where to save the PDFs", start)
    if picked: st.session_state.pdf_out_dir = os.path.normpath(picked)

def _pdf_cb_go():
    st.session_state.pdf_job = {"opts": _pdf_opts(), "started": False, "interrupted": False,
                                "finished": False, "total": 0, "secs": 0.0}
    st.session_state.pdf_results = None
    st.session_state.pdf_step = "processing"

def _pdf_opts() -> dict:
    ss = st.session_state
    out = (ss.get("pdf_out_dir") or "").strip().strip('"').strip("'").strip()
    max_mb = ss.get("pdf_max_mb")
    return {
        "dest_mode": ss.get("pdf_dest_mode") or _PDF_DEST_SAME,
        "out_dir":   os.path.normpath(os.path.expandvars(out)) if out else "",
        "use_sub":   bool(ss.get("pdf_use_sub")),
        "sub_name":  (ss.get("pdf_sub_name") or "").strip(),
        "exists":    ss.get("pdf_exists") or _PDF_EXISTS_REPLACE,
        "max_mb":    float(max_mb) if max_mb else None,
        "exclude":   [s.strip() for s in re.split(r"[,;\n]", ss.get("pdf_exclude") or "") if s.strip()],
    }

def _pdf_sub_problem(name) -> Optional[str]:
    if not name: return "Enter a name for the subfolder, or untick **Save into a subfolder**."
    if _PDF_BAD_NAME.search(name) or name in (".", "..") or name.endswith("."):
        return 'The subfolder name can\'t contain \\ / : * ? " < > | or end with a dot.'
    return None

def _pdf_dest_dir(src, opts) -> Optional[str]:
    """The folder a workbook's PDF is saved in; None while no usable save folder is set."""
    if opts["dest_mode"] == _PDF_DEST_SAME: base = os.path.dirname(src)
    elif opts["out_dir"] and os.path.isabs(opts["out_dir"]): base = opts["out_dir"]
    else: return None
    if opts["use_sub"] and not _pdf_sub_problem(opts["sub_name"]):
        return os.path.join(base, opts["sub_name"])
    return base

def _pdf_has_pdf(dest_dir, stem) -> bool:
    """A PDF of that name is already there (whole, or split into _part1, _part2, …)."""
    return (os.path.exists(os.path.join(dest_dir, stem + ".pdf"))
            or os.path.exists(os.path.join(dest_dir, stem + "_part1.pdf")))

def _pdf_plan(files, opts) -> List[dict]:
    """What happens to each file of the list; the same decision for the preview table and
    for the conversion. action: new | replace | skip | unticked | missing | no_dest.
    The PDF is named after the workbook; a clash with another file of the list, or with
    a PDF already there when "Keep both" is chosen, gets " (1)", " (2)", … added."""
    plan: List[dict] = []; taken: Set[str] = set()
    for f in files:
        src = f["path"]
        row = {"src": src, "dest_dir": None, "stem": None, "action": "", "note": ""}
        plan.append(row)
        if not f["include"]:
            row.update(action="unticked", note="Not converted (unticked)"); continue
        if not os.path.isfile(src):
            row.update(action="missing", note="Excel file not found: moved, renamed or deleted?"); continue
        dest = _pdf_dest_dir(src, opts)
        if dest is None:
            row.update(action="no_dest", note="Choose the save folder in step 2"); continue
        stem = os.path.splitext(os.path.basename(src))[0]
        def _free(s, _dest=dest): return os.path.normcase(os.path.join(_dest, s)) not in taken
        on_disk = _pdf_has_pdf(dest, stem)
        if _free(stem) and not on_disk:
            action, note = "new", ""
        elif _free(stem) and opts["exists"] == _PDF_EXISTS_REPLACE:
            action, note = "replace", "Replaces the PDF already there"
        elif _free(stem) and opts["exists"] == _PDF_EXISTS_SKIP:
            action, note = "skip", "Skipped: a PDF with this name is already there"
        else:
            why = ("A PDF with this name is already there (kept)" if _free(stem)
                   else "Another file in the list has the same name")
            n = 1
            while not _free(f"{stem} ({n})") or _pdf_has_pdf(dest, f"{stem} ({n})"): n += 1
            stem = f"{stem} ({n})"
            action, note = "new", f"{why}, so saved as {stem}.pdf"
        if action != "skip": taken.add(os.path.normcase(os.path.join(dest, stem)))
        row.update(dest_dir=dest, stem=stem, action=action, note=note)
    return plan

def _pdf_problems(plan, opts) -> List[str]:
    """Why Convert can't run yet (empty = ready)."""
    probs: List[str] = []
    if opts["dest_mode"] == _PDF_DEST_CHOOSE:
        if not opts["out_dir"]:
            probs.append("Choose the folder to save the PDFs in (step 2).")
        elif not os.path.isabs(opts["out_dir"]):
            probs.append("Enter the full path of the save folder (step 2), for example C:\\Rate Pages\\PDFs.")
    if opts["use_sub"]:
        p = _pdf_sub_problem(opts["sub_name"])
        if p: probs.append(p)
    if not probs and not any(r["action"] in _PDF_CONVERT for r in plan):
        if not plan: probs.append("Add the Excel files to convert (step 1).")
        elif all(r["action"] == "unticked" for r in plan): probs.append("Tick at least one Excel file to convert (step 1).")
        else: probs.append("None of the ticked files can be converted: see the Note column in step 1.")
    return probs

def _pdf_missing_libs() -> Dict[str, bool]:
    import importlib.util
    out = {}
    for mod in ("win32com", "pikepdf"):
        try: out[mod] = importlib.util.find_spec(mod) is None
        except Exception: out[mod] = True
    return out

def _pdf_excel_running() -> bool:
    """Has the user an Excel open? Converting closes every Excel (export_to_pdf starts with
    a clean slate). An Excel started by automation (this app's own, still closing down
    after a conversion, or an orphan) has -Embedding on its command line and holds none
    of the user's work, so it doesn't count. If the command lines can't be read, any
    Excel counts (the safe side)."""
    try:
        import pythoncom, win32com.client
        pythoncom.CoInitialize()
        try:
            procs = win32com.client.GetObject("winmgmts:").ExecQuery(
                "SELECT CommandLine FROM Win32_Process WHERE Name = 'EXCEL.EXE'")
            return any("-embedding" not in (p.CommandLine or "").lower() for p in procs)
        finally:
            pythoncom.CoUninitialize()
    except Exception:
        pass
    try:
        res = subprocess.run(["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/NH"],
                             capture_output=True, text=True, timeout=15,
                             creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        return "excel.exe" in res.stdout.lower()
    except Exception:
        return False

def _pdf_put(tmp_pdf, dest):
    """Copy a finished PDF into place. A PDF already there is replaced only once the new
    one is complete, so a failed or interrupted conversion never loses the old PDF."""
    partial = dest + ".partial"
    shutil.copyfile(tmp_pdf, partial)
    try:
        os.replace(partial, dest)
    except BaseException:
        try: os.remove(partial)
        except OSError: pass
        raise

def _pdf_convert_one(src, dest_dir, stem, opts, progress) -> List[str]:
    """Make one workbook's PDF in a temp folder with the rate pages' own export, split it
    if asked, then put it in dest_dir. Returns the PDFs saved (several when split)."""
    from BA.BApagebreaks import export_to_pdf, split_pdf_by_size
    tmp_dir = tempfile.mkdtemp(prefix="xl2pdf_")
    try:
        tmp_pdf = os.path.join(tmp_dir, stem + ".pdf")
        exclude = opts["exclude"] or None
        export_to_pdf(src, tmp_pdf, progress_callback=progress, exclude_sheets=exclude)
        if not (os.path.exists(tmp_pdf) and os.path.getsize(tmp_pdf) > 0):
            raise RuntimeError("Excel did not produce a PDF.")
        parts = [tmp_pdf]
        if opts["max_mb"]:
            parts = split_pdf_by_size(tmp_pdf, opts["max_mb"], xlsx_path=src,
                                      exclude_sheets=exclude, progress_callback=progress)
        progress("Saving the PDF…")
        os.makedirs(dest_dir, exist_ok=True)
        saved = []
        for part in parts:
            dest = os.path.join(dest_dir, os.path.basename(part))
            _pdf_put(part, dest); saved.append(dest)
        return saved
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

def _pdf_leftovers(dest_dir, stem, saved) -> List[str]:
    """Older PDFs of the same workbook still in the folder, e.g. X.pdf after the new PDF
    was split into X_part1.pdf + X_part2.pdf. Reported, never deleted."""
    mine = {os.path.normcase(p) for p in saved}
    pat = re.compile(re.escape(stem) + r"(?:_part\d+)?\.pdf", re.IGNORECASE)
    try: names = os.listdir(dest_dir)
    except OSError: return []
    return sorted(n for n in names if pat.fullmatch(n) and os.path.normcase(os.path.join(dest_dir, n)) not in mine)

def _pdf_error_text(exc) -> str:
    """A failure in words the user can act on, with the technical message after it."""
    msg = str(exc).strip() or type(exc).__name__
    low = msg.lower()
    if isinstance(exc, PermissionError) or "open in another program" in low or "permission denied" in low:
        return ("Could not save the PDF: close it if it is open (for example in Adobe Acrobat) and check "
                f"you can save to that folder. ({msg})")
    if isinstance(exc, FileNotFoundError):
        return f"File not found: it may have been moved or renamed. ({msg})"
    if "com_error" in type(exc).__name__.lower() or type(exc).__module__.startswith("pywintypes"):
        return f"Excel could not open or print this workbook: check it opens normally in Excel. ({msg})"
    return msg

def _pdf_size(n) -> str:
    if n is None: return "—"
    return f"{n / 1e6:,.1f} MB" if n >= 100_000 else f"{max(n / 1e3, 1):,.0f} KB"

def _pdf_secs(s) -> str:
    s = int(round(s or 0))
    return f"{s // 60}m {s % 60:02d}s" if s >= 60 else f"{s}s"

def _pdf_open(path):
    try: os.startfile(path)
    except Exception as exc: st.warning(f"Could not open {path}: {exc}")


# ─── EXCEL TO PDF — UI ────────────────────────────────────────────────────────
if active_tool == "pdf_converter":
    # Coming from another page: every option widget is new, put all values back. On the
    # page: only the save-folder box can have been hidden (shown for "One folder I choose").
    if not st.session_state.get("_pdf_on_page"):
        _pdf_keep_all(force=set(_PDF_KEEP))
    else:
        _pdf_keep_all(force=() if st.session_state.get("_pdf_out_dir_drawn") else ("pdf_out_dir",))
    st.session_state._pdf_on_page = True

    _job = st.session_state.pdf_job
    if st.session_state.pdf_step == "processing" and (_job is None or _job.get("started")):
        # the page was left or reloaded while converting: never start the same run twice
        st.session_state.pdf_step = "idle"
        if _job is not None: _job["interrupted"] = True
    busy  = st.session_state.pdf_step == "processing"
    files = st.session_state.pdf_files
    libs_missing = _pdf_missing_libs()

    # ── 1 · Excel files ───────────────────────────────────────────────────────
    spacer(8)
    st.markdown('<div class="sec-label">&#128196; &nbsp;1 &middot; Excel Files to Convert</div>', unsafe_allow_html=True)
    a1, a2, a3 = st.columns([1, 1, 1.3])
    with a1:
        st.button("➕  Add Excel Files…", key="pdf_add_files_btn", use_container_width=True, disabled=busy,
                  on_click=_pdf_cb_add_files,
                  help="Opens a Windows file picker. Select one file or many: Ctrl+click, Shift+click, "
                       "or Ctrl+A for every file in the folder. Click again to add files from another folder.")
    with a2:
        st.button("📁  Add a Folder…", key="pdf_add_folder_btn", use_container_width=True, disabled=busy,
                  on_click=_pdf_cb_add_folder,
                  help="Adds every Excel workbook (.xlsx, .xlsm, .xls) in the folder you pick.")
    with a3:
        st.checkbox("Include subfolders when adding a folder", key="pdf_recursive", disabled=busy)

    with st.expander("Or paste file / folder paths"):
        st.text_area("pdf_paste_box", key="pdf_paste", height=96, label_visibility="collapsed", disabled=busy,
                     placeholder="One path per line, for example\nC:\\Rate Pages\\TX BA Rate Pages.xlsx\n"
                                 "C:\\Rate Pages\\2026 Filing        (a folder adds every Excel file in it)")
        st.markdown('<p class="f-hint">Tip: in File Explorer, select the files, right-click and choose '
                    '<b>Copy as path</b>, then paste here.</p>', unsafe_allow_html=True)
        st.button("Add These Paths", key="pdf_paste_btn", disabled=busy, on_click=_pdf_cb_paste)

    _note = st.session_state.pdf_notice
    st.session_state.pdf_notice = None
    if _note: getattr(st, _note[0])(_note[1])

    opts = _pdf_opts()
    plan = _pdf_plan(files, opts)
    n_conv    = sum(r["action"] in _PDF_CONVERT for r in plan)
    n_replace = sum(r["action"] == "replace" for r in plan)
    n_skip    = sum(r["action"] == "skip" for r in plan)
    n_missing = sum(r["action"] == "missing" for r in plan)
    n_untick  = sum(r["action"] == "unticked" for r in plan)

    if not files:
        spacer(4)
        st.markdown("""
        <div class="cmp-info-box">
          <strong>How to use</strong>
          <ol>
            <li>Click <strong>➕ Add Excel Files…</strong> and select the workbooks: as many as you like, and
                click it again to add files from another folder. Or add a whole folder.</li>
            <li>Choose where to save the PDFs: next to each Excel file, or all in one folder you choose.</li>
            <li>Check the options, then click <strong>📄 Convert</strong>.</li>
          </ol>
          Each workbook is printed by Excel exactly as its page setup says (page breaks, fit to page,
          print areas, headers and footers) with the <strong>Index</strong> sheet left out, as in the rate-page
          PDFs, then compressed without losing quality. Your Excel files are only read, never changed.
        </div>""", unsafe_allow_html=True)
    else:
        def _saved_to(src_dir, dest_dir):
            """Next to the Excel file: say so rather than repeat the long path."""
            rel = os.path.relpath(dest_dir, src_dir) if os.path.splitdrive(dest_dir)[0].lower() == \
                  os.path.splitdrive(src_dir)[0].lower() else ".."
            if rel == ".": return "Same folder"
            if not rel.startswith(".."): return "Same folder › " + rel
            return dest_dir
        _rows = []
        for f, r in zip(files, plan):
            try: _sz = os.path.getsize(f["path"])
            except OSError: _sz = None
            _conv = r["action"] in _PDF_CONVERT
            _rows.append({
                "Convert":    bool(f["include"]),
                "Excel File": os.path.basename(f["path"]),
                "Size":       _pdf_size(_sz),
                "Located In": os.path.dirname(f["path"]),
                "PDF Name":   f"{r['stem']}.pdf" if _conv else "—",
                "Saved To":   _saved_to(os.path.dirname(f["path"]), r["dest_dir"]) if _conv else "—",
                "Note":       r["note"],
            })
        _tkey = f"pdf_tbl_{st.session_state.pdf_tbl_ver}"
        st.data_editor(
            pd.DataFrame(_rows), key=_tkey, on_change=_pdf_table_edited, args=(_tkey,),
            hide_index=True, use_container_width=True, num_rows="fixed",
            height=min(38 + 35 * len(_rows), 456),
            disabled=True if busy else [c for c in _rows[0] if c != "Convert"],
            column_config={
                "Convert":    st.column_config.CheckboxColumn("Convert",
                                                              help="Untick a file to leave it out of this run."),
                "Excel File": st.column_config.TextColumn("Excel File", width="medium"),
                "Size":       st.column_config.TextColumn("Size", width="small"),
                "Located In": st.column_config.TextColumn("Located In", width="medium"),
                "PDF Name":   st.column_config.TextColumn("PDF Name", width="medium"),
                "Saved To":   st.column_config.TextColumn("Saved To", width="medium"),
                "Note":       st.column_config.TextColumn("Note", width="large"),
            },
        )
        _bits = [f"<strong>{_cmp_plural(len(files), 'file')}</strong> in the list",
                 f"<strong>{n_conv:,}</strong> to convert"]
        if n_replace: _bits.append(f"{n_replace:,} replace{'s' if n_replace == 1 else ''} a PDF already there")
        if n_skip:    _bits.append(f"{n_skip:,} skipped (PDF already there)")
        if n_missing: _bits.append(f"{n_missing:,} not found")
        if n_untick:  _bits.append(f"{n_untick:,} unticked")
        st.markdown(f'<p style="font-size:12.5px;color:var(--text);margin:4px 0 8px;">{" &middot; ".join(_bits)}</p>',
                    unsafe_allow_html=True)
        b1, b2, b3, b4, _ = st.columns([1, 1, 1.2, 1, 1.4])
        with b1:
            st.button("☑  Tick All", key="pdf_tick_all_btn", use_container_width=True, disabled=busy,
                      on_click=_pdf_cb_tick, args=(True,))
        with b2:
            st.button("☐  Untick All", key="pdf_untick_all_btn", use_container_width=True, disabled=busy,
                      on_click=_pdf_cb_tick, args=(False,))
        with b3:
            st.button("✂  Remove Unticked", key="pdf_remove_btn", use_container_width=True,
                      disabled=busy or not n_untick, on_click=_pdf_cb_remove_unticked)
        with b4:
            st.button("🗑  Clear List", key="pdf_clear_btn", use_container_width=True, disabled=busy,
                      on_click=_pdf_cb_clear)

    # ── 2 · Where to save ─────────────────────────────────────────────────────
    spacer(12)
    st.markdown('<div class="sec-label">&#128193; &nbsp;2 &middot; Where to Save the PDFs</div>', unsafe_allow_html=True)
    st.radio("pdf_dest_pick", options=[_PDF_DEST_SAME, _PDF_DEST_CHOOSE], key="pdf_dest_mode",
             horizontal=True, label_visibility="collapsed", disabled=busy)
    st.session_state._pdf_out_dir_drawn = st.session_state.pdf_dest_mode == _PDF_DEST_CHOOSE
    if st.session_state.pdf_dest_mode == _PDF_DEST_CHOOSE:
        p1, p2 = st.columns([4, 1])
        with p1:
            st.text_input("pdf_out_dir_box", key="pdf_out_dir", label_visibility="collapsed", disabled=busy,
                          placeholder="Paste a folder path or click Browse")
        with p2:
            st.button("Browse", key="pdf_browse_out_btn", use_container_width=True, disabled=busy,
                      on_click=_pdf_cb_browse_out)
        _out = opts["out_dir"]
        if not _out:
            st.markdown('<p class="f-hint">No folder chosen yet: paste a path or click <b>Browse</b>.</p>', unsafe_allow_html=True)
        elif not os.path.isabs(_out):
            st.markdown('<p class="f-hint">&#9888; Enter the full folder path, for example <code>C:\\Rate Pages\\PDFs</code>.</p>', unsafe_allow_html=True)
        elif os.path.isdir(_out):
            st.markdown(f'<p class="f-ok">&#10003; &nbsp;Every PDF will be saved in <code>{_cmp_esc(_out)}</code></p>', unsafe_allow_html=True)
        else:
            st.markdown(f'<p class="f-hint">&#9888; <code>{_cmp_esc(_out)}</code> doesn\'t exist yet: it will be created when you convert.</p>', unsafe_allow_html=True)
    else:
        st.markdown('<p class="f-hint">Each PDF is saved next to its Excel file with the same name, for example '
                    '<code>TX BA Rate Pages.xlsx</code> &rarr; <code>TX BA Rate Pages.pdf</code>.</p>', unsafe_allow_html=True)
    spacer(4)
    s1, s2, _ = st.columns([1.1, 1.2, 2])
    with s1:
        st.checkbox("Save into a subfolder named", key="pdf_use_sub", disabled=busy,
                    help="For example a PDFs folder next to each Excel file (or inside the folder you chose). "
                         "It is created if it doesn't exist.")
    with s2:
        st.text_input("pdf_sub_box", key="pdf_sub_name", label_visibility="collapsed", placeholder="PDFs",
                      disabled=busy or not st.session_state.pdf_use_sub)

    # ── 3 · Options ───────────────────────────────────────────────────────────
    spacer(12)
    st.markdown('<div class="sec-label">&#9881; &nbsp;3 &middot; Options</div>', unsafe_allow_html=True)
    o1, o2 = st.columns(2, gap="large")
    with o1:
        st.markdown('<p class="f-label">If a PDF with the same name is already there</p>', unsafe_allow_html=True)
        st.radio("pdf_exists_pick", options=[_PDF_EXISTS_REPLACE, _PDF_EXISTS_KEEP, _PDF_EXISTS_SKIP],
                 key="pdf_exists", label_visibility="collapsed", disabled=busy)
        st.markdown('<p class="f-hint">The old PDF is replaced only once the new one is ready, so a failed '
                    'conversion never loses it.</p>', unsafe_allow_html=True)
    with o2:
        st.markdown('<p class="f-label">Max PDF size (MB, optional)</p>', unsafe_allow_html=True)
        st.number_input("pdf_max_mb_box", key="pdf_max_mb", min_value=0.1, step=1.0, value=None,
                        placeholder="No limit: one PDF per workbook", label_visibility="collapsed",
                        disabled=busy or libs_missing["pikepdf"])
        st.markdown('<p class="f-hint">Leave blank for one PDF per workbook. A PDF larger than this is split into '
                    '"_part1", "_part2", … each under the limit; a sheet\'s pages stay together whenever they fit.</p>',
                    unsafe_allow_html=True)
    with st.expander("More options"):
        st.markdown('<p class="f-label">Leave out these sheets (optional)</p>', unsafe_allow_html=True)
        st.text_input("pdf_exclude_box", key="pdf_exclude", label_visibility="collapsed", disabled=busy,
                      placeholder="Sheet names separated by commas, for example TRDEF")
        st.markdown('<p class="f-hint">The <b>Index</b> sheet is always left out, as in the rate-page PDFs. '
                    'A name a workbook doesn\'t have is simply ignored.</p>', unsafe_allow_html=True)

    # ── 4 · Convert ───────────────────────────────────────────────────────────
    spacer(12)
    st.markdown('<div class="sec-label">&#128424; &nbsp;4 &middot; Convert</div>', unsafe_allow_html=True)
    problems = _pdf_problems(plan, opts)
    if libs_missing["win32com"]:
        problems.insert(0, "Converting needs Microsoft Excel and the pywin32 package on this computer (pip install pywin32).")
    if libs_missing["pikepdf"]:
        st.info("pikepdf isn't installed, so the PDFs are saved uncompressed (about 5x larger) and can't be split. "
                "Run `pip install pikepdf` to compress them.", icon="ℹ️")
    excel_open = (not busy and not problems and n_conv > 0 and _pdf_excel_running())
    ok_close = True
    if excel_open:
        st.warning("**Excel is open on this computer.** Converting uses Excel and closes every Excel window "
                   "**without saving**. Save your work first.", icon="⚠️")
        ok_close = st.checkbox("I've saved my work, it's OK to close Excel",
                               key=f"pdf_excel_ok_{st.session_state.pdf_run_no}")
    g1, g2 = st.columns([2, 1])
    with g1:
        if n_conv and not problems:
            if opts["dest_mode"] == _PDF_DEST_SAME: _where = "next to each Excel file"
            else: _where = f"in <code>{_cmp_esc(opts['out_dir'])}</code>"
            if opts["use_sub"]: _where += f", in a <b>{_cmp_esc(opts['sub_name'])}</b> subfolder"
            _extra = []
            if n_replace: _extra.append(f"{n_replace:,} replace{'s' if n_replace == 1 else ''} a PDF already there")
            if n_skip:    _extra.append(f"{n_skip:,} skipped")
            if opts["max_mb"]: _extra.append(f"split if over {opts['max_mb']:g} MB")
            if opts["exclude"]: _extra.append("also leaving out " + ", ".join(_cmp_esc(s) for s in opts["exclude"]))
            st.markdown(f'<p style="font-size:13px;color:var(--text);margin:8px 0 0;line-height:1.6;">'
                        f'<b>{_cmp_plural(n_conv, "PDF")}</b> will be saved {_where}.'
                        + (f'<br><span style="color:var(--muted);font-size:12px;">{" &middot; ".join(_extra)}</span>' if _extra else "")
                        + '</p>', unsafe_allow_html=True)
        for _p in problems:
            st.markdown(f'<p class="f-hint" style="font-size:12px;">&#9432; &nbsp;{_p}</p>', unsafe_allow_html=True)
    with g2:
        _label = ("⏳  Converting…" if busy else
                  f"📄  Convert {n_conv} Workbook{'s' if n_conv != 1 else ''} to PDF" if n_conv else "📄  Convert to PDF")
        st.button(_label, key="pdf_go_btn", type="primary", use_container_width=True,
                  disabled=busy or bool(problems) or not ok_close, on_click=_pdf_cb_go)
        st.markdown('<p class="f-hint" style="text-align:center;">Uses Microsoft Excel &middot; open Excel windows '
                    'are closed while converting</p>', unsafe_allow_html=True)

    # ── Converting ────────────────────────────────────────────────────────────
    if busy:
        _job = st.session_state.pdf_job
        _job["started"] = True                      # a reload from here on is an interruption
        _jopts = _job["opts"]
        _jplan = _pdf_plan(st.session_state.pdf_files, _jopts)
        _results: List[dict] = []
        st.session_state.pdf_results = _results     # filled as it goes: kept if interrupted
        _todo = sum(r["action"] in _PDF_CONVERT for r in _jplan)
        _job["total"] = _todo
        spacer(6)
        _prog = st.progress(0.0, text="Starting…")
        _loader = st.empty()
        _log = st.container()
        _t_all = time.perf_counter(); _k = 0
        for r in _jplan:
            _name = os.path.basename(r["src"])
            _base = {"src": r["src"], "name": _name, "dest_dir": r["dest_dir"], "action": r["action"],
                     "pdfs": [], "bytes": 0, "secs": 0.0, "note": r["note"], "leftovers": [], "error": ""}
            if r["action"] == "skip":
                _results.append({**_base, "status": "skipped"}); continue
            if r["action"] == "missing":
                _results.append({**_base, "status": "error",
                                 "error": "Excel file not found: it was moved, renamed or deleted."}); continue
            if r["action"] not in _PDF_CONVERT: continue
            _k += 1
            _prog.progress((_k - 1) / max(_todo, 1), text=f"Converting {_k} of {_todo}: {_name}")
            def _cb(msg, _i=_k, _nm=_name):
                _loader.markdown(f'<div class="inline-loader"><div class="spin-ring"></div><div>'
                                 f'<div class="loader-label">[{_i}/{_todo}] &nbsp;{_cmp_esc(_nm)}</div>'
                                 f'<div class="loader-sub">{_cmp_esc(str(msg))}</div></div></div>', unsafe_allow_html=True)
            _cb("Starting…")
            _t0 = time.perf_counter()
            try:
                _saved = _pdf_convert_one(r["src"], r["dest_dir"], r["stem"], _jopts, _cb)
                _res = {**_base, "status": "ok", "pdfs": _saved, "secs": time.perf_counter() - _t0,
                        "bytes": sum(os.path.getsize(p) for p in _saved)}
                if r["action"] == "replace": _res["leftovers"] = _pdf_leftovers(r["dest_dir"], r["stem"], _saved)
                _log.markdown(f"✅ &nbsp;**{_cmp_esc(_name)}** &rarr; {', '.join(_cmp_esc(os.path.basename(p)) for p in _saved)} "
                              f"&nbsp;·&nbsp; {_pdf_size(_res['bytes'])} &nbsp;·&nbsp; {_pdf_secs(_res['secs'])}")
            except Exception as exc:
                import traceback; traceback.print_exc()
                _res = {**_base, "status": "error", "error": _pdf_error_text(exc), "secs": time.perf_counter() - _t0}
                _log.markdown(f"❌ &nbsp;**{_cmp_esc(_name)}**: {_cmp_esc(_res['error'])}")
            _results.append(_res)
        _prog.progress(1.0, text="Done")
        _job["secs"] = time.perf_counter() - _t_all
        _job["finished"] = True
        st.session_state.pdf_step = "idle"
        st.session_state.pdf_run_no += 1
        _pdf_keep_all(save=True)
        st.rerun()

    # ── Results of the last run ───────────────────────────────────────────────
    _res_all = st.session_state.pdf_results
    if _res_all is not None and not busy:
        _job = st.session_state.pdf_job or {}
        _ok   = [r for r in _res_all if r["status"] == "ok"]
        _skip = [r for r in _res_all if r["status"] == "skipped"]
        _bad  = [r for r in _res_all if r["status"] == "error"]
        _n_pdfs = sum(len(r["pdfs"]) for r in _ok)
        spacer(14)
        st.markdown('<div class="sec-label">&#9989; &nbsp;Results</div>', unsafe_allow_html=True)
        if _job.get("interrupted"):
            st.warning(f"The conversion was interrupted (the page was left or reloaded while it ran): "
                       f"{len(_ok)} of {_job.get('total', '?')} workbooks were converted. Click **Convert** again "
                       "for the rest; choose **Skip that file** to leave the finished ones alone.", icon="⚠️")
        elif not _bad and _ok:
            st.success(f"Done: {_cmp_plural(len(_ok), 'workbook')} converted in {_pdf_secs(_job.get('secs'))}.", icon="✅")
        st.markdown(f"""
        <div class="cmp-metric-grid">
          <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:#10b981">{len(_ok)}</div><div class="cmp-metric-label">Workbooks Converted</div></div>
          <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:var(--nw-deep)">{_n_pdfs}</div><div class="cmp-metric-label">PDF Files Saved</div></div>
          <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:var(--muted)">{len(_skip)}</div><div class="cmp-metric-label">Skipped</div></div>
          <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:#ef4444">{len(_bad)}</div><div class="cmp-metric-label">Failed</div></div>
          <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:var(--nw-blue)">{_pdf_size(sum(r['bytes'] for r in _ok)) if _ok else "—"}</div><div class="cmp-metric-label">Total PDF Size</div></div>
          <div class="cmp-metric-card"><div class="cmp-metric-val" style="color:var(--gold)">{_pdf_secs(_job.get('secs'))}</div><div class="cmp-metric-label">Time</div></div>
        </div>""", unsafe_allow_html=True)
        _tbl = []
        for r in _res_all:
            if r["status"] == "ok":
                _what = "✅ Saved" + (" (replaced the old PDF)" if r["action"] == "replace" else "")
                if len(r["pdfs"]) > 1: _what += f", split into {len(r['pdfs'])} parts"
            elif r["status"] == "skipped": _what = "⏭ Skipped: PDF already there"
            else: _what = "❌ Failed"
            _tbl.append({"Excel File": r["name"], "Result": _what,
                         "PDF": ", ".join(os.path.basename(p) for p in r["pdfs"]) or "—",
                         "Size": _pdf_size(r["bytes"]) if r["pdfs"] else "—",
                         "Time": _pdf_secs(r["secs"]) if r["secs"] else "—",
                         "Saved In": r["dest_dir"] or "—"})
        st.dataframe(pd.DataFrame(_tbl), use_container_width=True, hide_index=True,
                     height=min(38 + 35 * len(_tbl), 456))
        for r in _bad:
            st.error(f"**{r['name']}**: {r['error']}")
        _left = [r for r in _ok if r["leftovers"]]
        if _left:
            st.info("These older PDFs of the same workbooks are still in their folders (left as they were, not deleted): "
                    + "; ".join(f"{', '.join(r['leftovers'])} (in {r['dest_dir']})" for r in _left), icon="ℹ️")
        if _ok:
            _all_pdfs = [p for r in _ok for p in r["pdfs"]]
            spacer(4)
            st.markdown('<p class="f-label">Open a PDF or its folder</p>', unsafe_allow_html=True)
            q1, q2, q3 = st.columns([3, 1, 1])
            with q1:
                _sel = st.selectbox("pdf_open_pick", options=_all_pdfs, key="pdf_open_sel", label_visibility="collapsed",
                                    format_func=lambda p: f"{os.path.basename(p)}   —   {os.path.dirname(p)}")
            with q2:
                if st.button("📄  Open PDF", key="pdf_open_pdf_btn", use_container_width=True) and _sel:
                    _pdf_open(_sel)
            with q3:
                if st.button("📂  Open Folder", key="pdf_open_dir_btn", use_container_width=True) and _sel:
                    _pdf_open(os.path.dirname(_sel))

    spacer(24)
    st.markdown('<div style="padding-top:14px;border-top:1px solid var(--border);"><p style="font-size:10px;color:#8892A4;letter-spacing:0.8px;text-transform:uppercase;text-align:center;margin:0;line-height:1.9;">Nationwide Insurance &nbsp;&middot;&nbsp; BA Analytics Division<br>Internal Use Only</p></div>', unsafe_allow_html=True)
    _pdf_keep_all(save=True)