# ==============================================================================
# FCPRatePages.py  —  Farm Commercial Property (Farm CP) orchestration
# ------------------------------------------------------------------------------
# Same shape as CP/CPRatePages.py and BA/BARatePages.py:
#     inspect_ratebook()  quick look at an uploaded ratebook (state, date, problems)
#     run()               NWAG ratebook, then optionally CW (uploaded bytes) -> saved .xlsx
#     generate_pdf_only() .xlsx -> PDF through Excel's own print engine
# The page layout is in FCPRates.py, the page contents in the FCP Input File
# (fcp_config.py). The PDF is the shared exporter in BA/BApagebreaks.py, the
# same one every LOB uses.
# ==============================================================================

import io
import logging
import os
import time
from pathlib import Path
from typing import Callable, Dict, Iterable, Optional

import pandas as pd

from BA.BApagebreaks import _sanitize_xlsx, export_to_pdf
from . import FCPRates
from .fcp_config import load_fcp_config

logger = logging.getLogger(__name__)

OUTPUT_NAME = "{state_abb} {effective} Farm CP Rate Pages"      # + .xlsx / .pdf


def load_ratebook(source, which: str = "NWAG") -> pd.ExcelFile:
    """Open the uploaded ratebook (bytes, file-like or path)."""
    try:
        if isinstance(source, (bytes, bytearray)):
            return pd.ExcelFile(io.BytesIO(source))
        if hasattr(source, "read"):
            return pd.ExcelFile(io.BytesIO(source.read()))
        return pd.ExcelFile(str(source))
    except Exception as exc:
        raise ValueError(f"The {which} ratebook could not be opened as an Excel workbook ({exc}).") from exc


def inspect_ratebook(source) -> Dict[str, object]:
    """What the app shows as soon as a ratebook is uploaded:
    {"state", "state_abb", "effective" (MM-DD-YYYY), "sheets" [sheet names], "error"}."""
    out = {"state": "", "state_abb": "", "effective": "", "sheets": [], "error": ""}
    try:
        rb = load_ratebook(source)
        out["sheets"] = list(rb.sheet_names)
        info = FCPRates.get_rate_book_info(rb)
        out.update(state=info.state, state_abb=info.state_abb, effective=FCPRates.file_date(info))
    except Exception as exc:
        out["error"] = str(exc)
    return out


def inspect_cw_ratebook(source) -> Dict[str, object]:
    """What the app needs from an uploaded Countrywide ratebook: {"sheets" [sheet names], "error"}."""
    try:
        return {"sheets": list(load_ratebook(source, "Countrywide").sheet_names), "error": ""}
    except Exception as exc:
        return {"sheets": [], "error": str(exc)}


def run(folder_selected: str, nwag_ratebook, pages: Optional[Iterable[str]] = None,
        progress_callback: Optional[Callable[[str], None]] = None, cw_ratebook=None) -> Dict[str, str]:
    """
    Build the Farm CP rate pages from the NWAG ratebook and save them in folder_selected.

    cw_ratebook (optional): the Countrywide ratebook. A table is read from NWAG when NWAG has it,
    otherwise from CW. The state and effective date always come from NWAG.

    pages: the PageCodes to build (from the FCP Input File); None builds every page.
    Returns {"xlsx": saved workbook, "pdf": where generate_pdf_only() should write the PDF,
             "notes": [{"level": "info"|"warning", "text": ...}] for the app to show
             (ratebook rows a page left out, values its number format rounds or blows up,
             values typed on the Input File rather than read from the ratebook)}.
    """
    t0 = time.perf_counter()
    ui_say = progress_callback or (lambda _msg: None)

    def say(msg):
        print(f"[FCP {time.perf_counter() - t0:6.1f}s] {msg}", flush=True)
        logger.info(msg)
        ui_say(msg)

    say("Reading the FCP Input File...")
    cfg = load_fcp_config()
    wanted = None if pages is None else set(pages)
    chosen = [p for p in cfg.pages if wanted is None or p.code in wanted]
    if not chosen:
        raise ValueError("Select at least one rate page to build.")

    say("Opening the NWAG ratebook...")
    if not nwag_ratebook:
        raise ValueError("Upload the NWAG ratebook.")
    rb = load_ratebook(nwag_ratebook)
    info = FCPRates.get_rate_book_info(rb)
    say(f"State: {info.state} ({info.state_abb}), effective {FCPRates.file_date(info)}")
    source = rb
    if cw_ratebook:
        say("Opening the Countrywide ratebook...")
        source = FCPRates.RatebookHierarchy(rb, load_ratebook(cw_ratebook, "Countrywide"))
    missing = FCPRates.missing_sheets(source, chosen)
    if missing:
        who = "Neither the NWAG nor the Countrywide ratebook has a" if cw_ratebook else "The NWAG ratebook has no"
        hint = "" if cw_ratebook else " If these are countrywide tables, upload the Countrywide ratebook too."
        raise ValueError(f"{who} " + ("; " if cw_ratebook else "; no ").join(
            f"'{sheet}' sheet (needed for the {tab} page)" for tab, sheet in missing)
            + ". Is this the Farm Commercial Property ratebook?" + hint)

    notes = []
    book = FCPRates.build_workbook(source, info, chosen, cfg, progress=say, notes=notes)
    if cw_ratebook:
        notes = source.report() + notes
    for n in notes:
        say(n["text"])

    out_dir = Path(folder_selected)
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = OUTPUT_NAME.format(state_abb=info.state_abb, effective=FCPRates.file_date(info))
    xlsx = out_dir / f"{stem}.xlsx"
    say("Saving the workbook...")
    try:
        book.save(xlsx)
    except PermissionError:
        raise PermissionError(f"Close '{xlsx.name}' in Excel and try again.") from None
    _sanitize_xlsx(str(xlsx))
    say(f"Successfully completed in {time.perf_counter() - t0:0.1f} seconds! 🎉")
    return {"xlsx": str(xlsx), "pdf": str(out_dir / f"{stem}.pdf"), "notes": notes}


def generate_pdf_only(xlsx_path: str, pdf_path: str,
                      progress_callback: Optional[Callable[[str], None]] = None) -> str:
    """Convert the saved rate-page workbook to PDF (every print setting in the file is honoured)."""
    t0 = time.perf_counter()
    out = export_to_pdf(xlsx_path, pdf_path, progress_callback=progress_callback)
    if not (os.path.exists(out) and os.path.getsize(out) > 0):
        raise RuntimeError(f"PDF was not created at {out}")
    if progress_callback:
        progress_callback(f"PDF created in {time.perf_counter() - t0:0.1f}s — {os.path.basename(out)} 🎉")
    return out
