"""
fcp_config.py
=============
Reads "FCP/FCP Input File.xlsx": the file a non-technical person edits to change the Farm
Commercial Property (Farm CP) rate pages. It holds the fonts and margins, the header and
footer text, the list of rate pages (tab name, title, sub-title, ratebook sheet), and the
columns each page shows. This is the ONLY place that reads that workbook (same idea as
BOP/bop_config.py).

The file is read again whenever it has been saved, so an edit is used on the next run
without restarting the app. A mistake in it is reported in plain words, naming the tab
and the row to fix.
"""

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Optional, Tuple

from openpyxl import load_workbook

from config.constants import FCP_INPUT_FILE

PROJECT_ROOT = Path(__file__).resolve().parents[1]

# Tab name -> the column headings its first row must have (a "What it does" column is ignored).
_TABS = {
    "Formatting Defaults": ("Setting", "Value"),
    "Header Footer Text":  ("Field", "Value"),
    "Rate Pages":          ("PageCode", "TabName", "Title", "Subtitle", "RatebookSheet"),
    "Page Columns":        ("PageCode", "RatebookColumn", "Heading", "NumberFormat"),
}
_NUMBER_SETTINGS = ("FontSize", "HeaderFontSize", "FooterFontSize", "LeftMargin", "RightMargin",
                    "TopMargin", "BottomMargin", "HeaderMargin", "FooterMargin")
_TEXT_SETTINGS = ("FontName", "HeaderFontName", "FooterFontName", "BorderColor", "EffectiveDateFormat")
_HEADER_FOOTER_FIELDS = ("HeaderLeftText", "HeaderCenterTemplate", "HeaderRightTemplate",
                         "FooterLeftTemplate", "FooterCenterTemplate", "FooterRightTemplate")
_BAD_TAB_CHARS = set('[]:*?/\\')


class InputFileError(ValueError):
    """A problem in the FCP Input File, described in plain words."""


@dataclass(frozen=True)
class PageColumn:
    ratebook_column: str      # column heading in the ratebook sheet, e.g. "Factor"
    heading: str              # heading printed on the rate page, e.g. "LCM"
    number_format: str        # Excel number format, e.g. "#,##0.000" ("General" if left blank)


@dataclass(frozen=True)
class RatePage:
    code: str                 # short key that links the two tabs, e.g. "LCM"
    tab: str                  # sheet tab name in the rate-page workbook (also printed in the footer)
    title: str                # first line, bold and underlined
    subtitle: str             # line under the title
    ratebook_sheet: str       # sheet read from the NWAG ratebook
    columns: Tuple[PageColumn, ...]


@dataclass(frozen=True)
class FCPConfig:
    formatting: Dict[str, object]
    header_footer: Dict[str, str]
    pages: Tuple[RatePage, ...]
    path: str

    @property
    def date_format(self) -> str:
        """EffectiveDateFormat ("MM-DD-YYYY") as a strftime pattern ("%m-%d-%Y")."""
        return _strftime_pattern(str(self.formatting["EffectiveDateFormat"]))


def input_file_path(path: Optional[str] = None) -> Path:
    p = Path(path or FCP_INPUT_FILE)
    return p if p.is_absolute() else PROJECT_ROOT / p


_cache: Dict[Tuple[str, float], FCPConfig] = {}


def load_fcp_config(path: Optional[str] = None) -> FCPConfig:
    """The FCP Input File's settings. Re-read only when the file has changed since last time."""
    p = input_file_path(path)
    try:
        stamp = p.stat().st_mtime
    except OSError:
        raise InputFileError(f"The FCP Input File was not found at {p}.") from None
    key = (str(p), stamp)
    if key not in _cache:
        _cache.clear()
        _cache[key] = _read(p)
    return _cache[key]


# ── reading ──────────────────────────────────────────────────────────────────

def _text(v) -> str:
    return "" if v is None else str(v).strip()


def _rows(wb, tab):
    """(row number, {heading: value}) for each non-blank row below the heading row."""
    if tab not in wb.sheetnames:
        raise InputFileError(f"FCP Input File: the '{tab}' tab is missing.")
    rows = wb[tab].iter_rows(values_only=True)
    first = next(rows, ())
    names = [_text(v) for v in first]
    missing = [h for h in _TABS[tab] if h not in names]
    if missing:
        raise InputFileError(f"FCP Input File, '{tab}' tab: row 1 must have the column heading(s) "
                             f"{', '.join(missing)}. Put the headings back as they were.")
    pos = {h: names.index(h) for h in _TABS[tab]}
    for n, row in enumerate(rows, start=2):
        rec = {h: (row[i] if i < len(row) else None) for h, i in pos.items()}
        if all(_text(v) == "" for v in rec.values()):
            continue
        yield n, rec


def _read(p: Path) -> FCPConfig:
    try:
        wb = load_workbook(str(p), read_only=True, data_only=True)
    except Exception as exc:
        raise InputFileError(f"The FCP Input File could not be opened ({p}): {exc}. "
                             "If it is open in Excel, that is fine; if it is damaged, restore it.") from exc
    try:
        formatting = _read_settings(wb)
        header_footer = _read_header_footer(wb)
        pages = _read_pages(wb)
    finally:
        wb.close()
    return FCPConfig(formatting=formatting, header_footer=header_footer, pages=pages, path=str(p))


def _read_settings(wb) -> Dict[str, object]:
    tab = "Formatting Defaults"
    out = {}
    for n, rec in _rows(wb, tab):
        name, value = _text(rec["Setting"]), rec["Value"]
        if name in _NUMBER_SETTINGS:
            try:
                value = float(value)
            except (TypeError, ValueError):
                raise InputFileError(f"FCP Input File, '{tab}' tab, row {n}: {name} must be a number "
                                     f"(found {value!r}).") from None
            if value <= 0 and not name.endswith("Margin"):
                raise InputFileError(f"FCP Input File, '{tab}' tab, row {n}: {name} must be more than 0.")
            if value < 0:
                raise InputFileError(f"FCP Input File, '{tab}' tab, row {n}: {name} cannot be negative.")
        else:
            value = _text(value)
        out[name] = value
    missing = [s for s in _NUMBER_SETTINGS + _TEXT_SETTINGS if s not in out or out[s] == ""]
    if missing:
        raise InputFileError(f"FCP Input File, '{tab}' tab: give a value for {', '.join(missing)}.")
    color = str(out["BorderColor"]).lstrip("#").upper()
    if not re.fullmatch(r"[0-9A-F]{6}", color):
        raise InputFileError(f"FCP Input File, '{tab}' tab: BorderColor must be a 6-character colour code "
                             f"such as 000000 (black) or C1C1C1 (grey); found {out['BorderColor']!r}.")
    out["BorderColor"] = color
    _strftime_pattern(out["EffectiveDateFormat"])          # checks it
    return out


def _read_header_footer(wb) -> Dict[str, str]:
    tab = "Header Footer Text"
    out = {f: "" for f in _HEADER_FOOTER_FIELDS}
    for n, rec in _rows(wb, tab):
        name = _text(rec["Field"])
        if name not in out:
            raise InputFileError(f"FCP Input File, '{tab}' tab, row {n}: unknown field {name!r}. "
                                 f"The fields are: {', '.join(_HEADER_FOOTER_FIELDS)}.")
        out[name] = "" if rec["Value"] is None else str(rec["Value"]).replace("\r\n", "\n")
    return out


def _read_pages(wb) -> Tuple[RatePage, ...]:
    pages, seen_tabs = {}, {}
    for n, rec in _rows(wb, "Rate Pages"):
        where = f"FCP Input File, 'Rate Pages' tab, row {n}"
        code, tab = _text(rec["PageCode"]), _text(rec["TabName"])
        if not code:
            raise InputFileError(f"{where}: PageCode is empty.")
        if code in pages:
            raise InputFileError(f"{where}: PageCode {code!r} is used twice; each page needs its own.")
        if not tab:
            raise InputFileError(f"{where}: TabName is empty.")
        if len(tab) > 31 or set(tab) & _BAD_TAB_CHARS or tab.lower() == "index":
            raise InputFileError(f"{where}: TabName {tab!r} is not allowed. Use up to 31 characters, "
                                 "without [ ] : * ? / \\, and not 'Index'.")
        if tab.lower() in seen_tabs:
            raise InputFileError(f"{where}: TabName {tab!r} is already used by page {seen_tabs[tab.lower()]}.")
        if not _text(rec["RatebookSheet"]):
            raise InputFileError(f"{where}: RatebookSheet is empty (which ratebook sheet does page {code} read?).")
        seen_tabs[tab.lower()] = code
        pages[code] = dict(code=code, tab=tab, title=_text(rec["Title"]), subtitle=_text(rec["Subtitle"]),
                           ratebook_sheet=_text(rec["RatebookSheet"]), columns=[])
    if not pages:
        raise InputFileError("FCP Input File, 'Rate Pages' tab: there are no rate pages listed.")

    for n, rec in _rows(wb, "Page Columns"):
        where = f"FCP Input File, 'Page Columns' tab, row {n}"
        code = _text(rec["PageCode"])
        if code not in pages:
            raise InputFileError(f"{where}: PageCode {code!r} is not on the 'Rate Pages' tab.")
        if not _text(rec["RatebookColumn"]):
            raise InputFileError(f"{where}: RatebookColumn is empty.")
        pages[code]["columns"].append(PageColumn(
            ratebook_column=_text(rec["RatebookColumn"]),
            heading=_text(rec["Heading"]) or _text(rec["RatebookColumn"]),
            number_format=_text(rec["NumberFormat"]) or "General"))

    out = []
    for code, p in pages.items():
        if not p["columns"]:
            raise InputFileError(f"FCP Input File: page {code} has no columns. Add at least one row for it "
                                 "on the 'Page Columns' tab.")
        out.append(RatePage(**{**p, "columns": tuple(p["columns"])}))
    return tuple(out)


_DATE_TOKENS = (("YYYY", "%Y"), ("YY", "%y"), ("MM", "%m"), ("DD", "%d"))


def _strftime_pattern(fmt: str) -> str:
    """'MM-DD-YYYY' -> '%m-%d-%Y'. Only MM, DD, YY / YYYY and separators are allowed."""
    out, rest = "", str(fmt).strip().upper()
    if not rest:
        raise InputFileError("FCP Input File, 'Formatting Defaults' tab: EffectiveDateFormat is empty.")
    while rest:
        for token, code in _DATE_TOKENS:
            if rest.startswith(token):
                out, rest = out + code, rest[len(token):]
                break
        else:
            if rest[0] in " -/.":
                out, rest = out + rest[0], rest[1:]
            else:
                raise InputFileError(f"FCP Input File, 'Formatting Defaults' tab: EffectiveDateFormat {fmt!r} "
                                     "can only use MM, DD, YY or YYYY with - / . or spaces between, "
                                     "for example MM-DD-YYYY.")
    return out
