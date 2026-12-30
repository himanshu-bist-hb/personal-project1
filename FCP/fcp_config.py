"""
fcp_config.py
=============
Reads "FCP/FCP Input File.xlsx": the file a non-technical person edits to change the Farm
Commercial Property (Farm CP) rate pages. It holds the fonts and margins, the header and
footer text, the list of rate pages (tab name, title, sub-title, ratebook sheet), and what
each page shows, which is one of:
  - the columns of one ratebook table ('Page Columns', optionally only some of its rows);
  - a short list of "label | value" lines, each value read from its own ratebook sheet (the
    row picked by WhereColumn / WhereValue when the sheet has several) or typed in ('Page
    Rows', e.g. the IRPM page; ListStyle Plain on 'Rate Pages' for unboxed lines, e.g. the
    Minimum Premium page);
  - class rates: one block per class under group headings, one column per construction
    ('Class Page Layout' + 'Class List', e.g. the Basic Group I page).
This is the ONLY place that reads that workbook (same idea as BOP/bop_config.py).

The file is read again whenever it has been saved, so an edit is used on the next run
without restarting the app. A mistake in it is reported in plain words, naming the tab
and the row to fix.
"""

import re
from dataclasses import dataclass
from datetime import date, datetime, time
from pathlib import Path
from typing import Dict, FrozenSet, Optional, Tuple

from openpyxl import load_workbook

from config.constants import FCP_INPUT_FILE

PROJECT_ROOT = Path(__file__).resolve().parents[1]

# Tab name -> the column headings its first row must have (a "What it does" column is ignored).
_TABS = {
    "Formatting Defaults": ("Setting", "Value"),
    "Header Footer Text":  ("Field", "Value"),
    "Rate Pages":          ("PageCode", "TabName", "Title", "Subtitle", "RatebookSheet"),
    "Page Columns":        ("PageCode", "RatebookColumn", "Heading", "NumberFormat"),
    "Page Rows":           ("PageCode", "Label", "RatebookSheet", "RatebookColumn", "Value", "NumberFormat"),
    "Class Page Layout":   ("PageCode", "Item", "PrintedText", "RatebookName", "NumberFormat", "Indent"),
    "Class List":          ("PageCode", "Group", "ClassCode", "Description"),
    "Page Blocks":         ("PageCode", "Type", "Block", "Text", "RatebookSheet", "RatebookColumn", "NumberFormat"),
}
# Columns a tab may have but need not, and tabs the file may leave out: an older Input File
# without them still works.
_OPTIONAL_COLUMNS = {
    "Rate Pages":   ("FooterCenter", "ListStyle", "TitleStyle", "HeadingStyle", "ColumnWidths",
                     "WhereColumn", "WhereValue", "LabelHeading", "ValueHeading", "FirstPage"),
    "Page Columns": ("ShowOnly", "IfBlank", "RatebookSheet", "GroupHeading", "Align", "RowOrder", "PrintAs", "RangeTo", "Block", "MatchColumn",
                     "WhereColumn", "WhereValue", "AndHigher",
                     "RangeStyle"),
    "Page Rows":    ("WhereColumn", "WhereValue"),
}
# ListStyle on 'Rate Pages' (a list page only) -> True when the lines are plain (no boxes, no blank rows).
# ... "wording": a table of typed wording: labels on the left (Alt+Enter for a second line), values centred, the
# two column widths from ColumnWidths (the PERP Risk Exposure page).
_LIST_STYLES = {"": False, "boxed": False, "plain": True, "wording": False}
# TitleStyle on 'Rate Pages' (any page) -> True when the sub-title sits directly under the title
# (no blank row between them), as on the filed Civil Authority page.
_TITLE_STYLES = {"": False, "normal": False, "together": True, "label": False}
# ... "label": the title is a bold label that is not underlined ("Rating Factor" on Money and Securities).
# HeadingStyle on 'Rate Pages' (a ratebook table page, or a list page with column headings): blank is boxed and bold (italic too if
# HeadingItalic); "italic" is boxed, italic, not bold (Cosmetic Exclusion); "open" has no boxes
# around the headings, not bold, a column's own heading italic and one across columns upright
# (Crime Endorsement); "regular" is boxed, neither bold nor italic (Business Income Coinsurance).
_HEADING_STYLES = {"": "bold", "bold": "bold", "italic": "italic", "open": "open", "regular": "regular"}
# As a 'Page Columns' RatebookColumn on a 'Page Blocks' page: print the Text of the block row the
# values come from (the coverage name), which the ratebook does not have.
TEXT_COLUMN = "(text)"
# ... and as one, leave an empty, unboxed cell, so that a table starts further right than the one above it.
BLANK_COLUMN = "(blank)"
# As a 'Page Columns' MatchColumn on a table page: the column's own sheet holds one value, printed on every row.
EVERY_ROW = "(every row)"
_BLOCK_TYPES = ("value", "label", "text", "table", "page break")
# In a 'Page Columns' RowOrder, this word stands for every number in the column, smallest first.
ROW_ORDER_NUMBERS = "numbers"
# Align on 'Page Columns': where the values of a column sit in their boxes.
_ALIGNS = {"": "center", "center": "center", "centre": "center", "left": "left", "right": "right"}
# ColumnWidths on 'Rate Pages' (a ratebook table page) -> True when every column is as wide as the
# widest one, as on the filed Large Premium Discount page. Blank: each fits its own longest entry.
# A number instead is the narrowest a column may be, in Excel column-width units, for a table whose
# own entries are too short to make the box the filed size (the one-column cause of loss factor pages).
_COLUMN_WIDTHS = {"": False, "fit": False, "equal": True}
_OPTIONAL_TABS = ("Page Rows", "Class Page Layout", "Class List", "Page Blocks")
_NUMBER_SETTINGS = ("FontSize", "HeaderFontSize", "FooterFontSize", "LeftMargin", "RightMargin",
                    "TopMargin", "BottomMargin", "HeaderMargin", "FooterMargin")
_TEXT_SETTINGS = ("FontName", "HeaderFontName", "FooterFontName", "BorderColor", "EffectiveDateFormat")
_YES_NO_SETTINGS = {"HeadingItalic": False}         # setting -> value used when the row is missing
_HEADER_FOOTER_FIELDS = ("HeaderLeftText", "HeaderCenterTemplate", "HeaderRightTemplate",
                         "FooterLeftTemplate", "FooterCenterTemplate", "FooterRightTemplate")
_BAD_TAB_CHARS = set('[]:*?/\\')


class InputFileError(ValueError):
    """A problem in the FCP Input File, described in plain words."""


def value_key(v) -> str:
    """How a ratebook value or a ShowOnly entry is compared: 31, 31.0 and "31" are the same,
    "00" stays "00", and text ignores case and surrounding spaces."""
    if isinstance(v, bool):
        return str(v).casefold()
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip().casefold()


def whole_number(v) -> Optional[int]:
    """v as a whole number, if it is one (31, 31.0, "31", "00"); None otherwise."""
    if isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        return int(v) if v.is_integer() else None
    text = str(v).strip()
    return int(text) if text.isdigit() else None


@dataclass(frozen=True)
class ShowOnly:
    """Which rows of a ratebook column a page shows, as typed on the 'Page Columns' tab,
    e.g. "31 to 38" or "31, 32, 35" or "Frame, Masonry"."""
    text: str                              # what was typed, for messages
    values: FrozenSet[str]                 # single entries, as value_key()
    ranges: Tuple[Tuple[int, int], ...]    # "31 to 38" -> (31, 38), both ends included

    def keeps(self, v) -> bool:
        if value_key(v) in self.values:
            return True
        n = whole_number(v)
        return n is not None and any(lo <= n <= hi for lo, hi in self.ranges)

    def listed(self) -> Tuple[str, ...]:
        """Every entry, ranges spelled out (only short ranges: a long one is not a list of codes)."""
        out = list(self.values)
        for lo, hi in self.ranges:
            if hi - lo <= 100:
                out += [str(n) for n in range(lo, hi + 1)]
        return tuple(dict.fromkeys(out))          # once each ("34, 31 to 38" lists 34 once)


@dataclass(frozen=True)
class PageColumn:
    ratebook_column: str      # column heading in the ratebook sheet, e.g. "Factor"
    heading: str              # heading printed on the rate page, e.g. "LCM"
    number_format: str        # Excel number format, e.g. "#,##0.000" ("General" if left blank)
    show_only: Optional[ShowOnly] = None     # None: every row of the ratebook table
    if_blank: object = None   # printed where the ratebook cell is blank (None: left blank)
    sheet: str = ""           # read from this ratebook sheet instead of the page's ("" = the page's): its own table
    group_heading: str = ""   # caption above the heading, across the neighbouring columns that share it
    align: str = "center"     # "left", "center" or "right"
    row_order: Tuple[str, ...] = ()          # order the table's rows by this column ((): the ratebook's order)
    print_as: Tuple[Tuple[str, str], ...] = ()   # (ratebook value, what is printed for it); (): the value itself
    range_to: str = ""        # the ratebook column with the top of a range whose bottom is ratebook_column
    match_column: str = ""    # 'Page Blocks' page: looked up in this column's own sheet, in the row whose
                              # match_column holds the same value as the table's first column
    where_column: str = ""    # cross table: the column holds this ratebook_column only from the rows
    where_value: str = ""     # whose where_column is where_value (* matches any text), e.g. Occupancy = Office
    range_dash: bool = False  # RangeStyle Dash: a range prints as "0-500", not "500 and less" / "0 - 500"
    and_higher: str = ""      # the last rows with the same values become one: "10000 and higher" (these words)


@dataclass(frozen=True)
class PageRow:
    """One "label | value" line of a list page (the 'Page Rows' tab), e.g. Maximum Credit | -50%."""
    label: str                # printed in the left box, e.g. "Maximum Credit"
    ratebook_sheet: str       # where the value is read ("" when it is typed in)
    ratebook_column: str      # the column heading above it in that sheet ("" when typed in)
    value: object             # the value typed on the Input File (None when read from the ratebook)
    number_format: str        # Excel number format of the value ("General" if left blank)
    where_column: str = ""    # when the sheet has several rows: the column that picks one, e.g. "PERP Indicator" ...
    where_value: object = None    # ... and its value in that row, e.g. False ("" / None: the sheet holds one value)

    @property
    def typed(self) -> bool:
        """True when the value is typed on the Input File, not read from the ratebook."""
        return not self.ratebook_column


@dataclass(frozen=True)
class TextLine:
    """A line of text between the title and a class page's table."""
    text: str
    indent: int               # how far right it starts (Excel's indent; 0 = flush left)


@dataclass(frozen=True)
class RateColumn:
    """One construction column of a class page. Several codes share a column when the filed page
    prints one rate for them, e.g. "Mod F.R (5) or Fire Res (6)"."""
    heading: str
    codes: Tuple[str, ...]    # ratebook construction codes, as value_key()


@dataclass(frozen=True)
class CoverageLine:
    label: str                # printed, e.g. "Contents (2)"
    code: str                 # ratebook coverage type, as value_key(), e.g. "persprop"


@dataclass(frozen=True)
class ClassLine:
    group: str                # group heading it is printed under, e.g. "GRAIN STORAGE"
    code: str                 # class code as typed, e.g. "9110"
    description: str          # not in the ratebook, so it comes from the Input File


@dataclass(frozen=True)
class ClassGrid:
    """A class page's layout ('Class Page Layout' tab) and its classes ('Class List' tab)."""
    text_lines: Tuple[TextLine, ...]
    description_heading: str
    class_heading: str
    coverage_heading: str
    construction_heading: str             # printed across the construction columns
    class_column: str                     # ratebook column headings
    coverage_column: str
    construction_column: str
    rate_column: str
    number_format: str
    missing_text: str                     # printed where the ratebook has no rate ("NA")
    coverages: Tuple[CoverageLine, ...]
    rate_columns: Tuple[RateColumn, ...]
    classes: Tuple[ClassLine, ...]


@dataclass(frozen=True)
class PageBlock:
    """One piece of a page built from the 'Page Blocks' tab, top to bottom."""
    kind: str                 # "value" (a label | value box), "label" (a boxed line), "text", "table" or
                              # "page break" (a new printed page, under the title again; text: its sub-title)
    text: str = ""            # the label, the boxed line or the text ("" for a table)
    row: Optional[PageRow] = None            # value: where its number is read
    columns: Tuple[PageColumn, ...] = ()     # table: its columns ('Page Columns' rows with its Block) ...
    sources: Tuple[Tuple[str, str], ...] = ()    # ... and (ratebook sheet, Text) stacked into it, in order
    tight: bool = False       # a text with no blank row above it (Block 'No gap' on its 'Page Blocks' row)
    bold: bool = False        # a text printed bold (Block 'Bold')


@dataclass(frozen=True)
class RatePage:
    code: str                 # short key that links the tabs, e.g. "LCM"
    tab: str                  # sheet tab name in the rate-page workbook (also printed in the footer)
    title: str                # first line, bold and underlined
    subtitle: str             # line under the title ("" = none: the table moves up a row). Several lines
                              # (Alt+Enter) are one row each: text that explains the table below it
    ratebook_sheet: str       # sheet read from the NWAG ratebook ("" allowed for a list page)
    columns: Tuple[PageColumn, ...]          # a table page: its columns ('Page Columns' tab) ...
    rows: Tuple[PageRow, ...] = ()           # ... or a list page: its lines ('Page Rows' tab) ...
    grid: Optional[ClassGrid] = None         # ... or a class page ('Class Page Layout' + 'Class List' tabs)
    footer_center: str = ""                  # this page's own bottom-middle text ("" = the usual one)
    plain: bool = False                      # list page: lines without boxes, no blank rows (ListStyle Plain)
    together: bool = False                   # sub-title directly under the title, no blank row (TitleStyle Together)
    heading_style: str = "bold"              # "bold", "italic", "open" or "regular" (HeadingStyle)
    equal_widths: bool = False               # every table column as wide as the widest (ColumnWidths Equal)
    where_column: str = ""                   # table page: print only the rows where this ratebook column ...
    where_value: object = None               # ... holds this value, e.g. Cause of Loss = Basic

    min_width: float = 0.0                   # no table column narrower than this (ColumnWidths as a number)
    list_headings: Tuple[str, ...] = ()      # list page: () or (LabelHeading, ValueHeading) above its two columns
    blocks: Tuple[PageBlock, ...] = ()       # ... or a page of blocks ('Page Blocks' tab)
    label_title: bool = False                # title bold but not underlined (TitleStyle Label)
    first_page: int = 1                      # number of the sheet's first printed page (FirstPage)
    widths: Tuple[float, ...] = ()           # page of blocks: the width of each column, left to right
                                             # (ColumnWidths as a list); () = fit the entries
    wording: bool = False                    # list page: ListStyle Wording (its widths are in widths)

    @property
    def is_list(self) -> bool:
        """A page of "label | value" lines (no column headings) rather than a ratebook table."""
        return bool(self.rows)

    @property
    def sheets(self) -> Tuple[str, ...]:
        """Every ratebook sheet the page reads (none for a list page whose values are all typed in)."""
        if self.blocks:
            found = [b.row.ratebook_sheet for b in self.blocks if b.row] + [s for b in self.blocks for s, _ in b.sources]
            found += [c.sheet for b in self.blocks for c in b.columns if c.match_column]
            return tuple(dict.fromkeys(found))
        if self.is_list:
            return tuple(dict.fromkeys(r.ratebook_sheet for r in self.rows if not r.typed))
        repeated = [c.sheet for c in self.columns if c.match_column == EVERY_ROW]
        return tuple(dict.fromkeys([sheet for sheet, _ in self.tables] + repeated)) or (self.ratebook_sheet,)

    @property
    def tables(self) -> Tuple[Tuple[str, Tuple[PageColumn, ...]], ...]:
        """A table page's tables, top to bottom: (ratebook sheet, its columns). The columns that
        read the page's own sheet make one table; each other sheet named on them makes another."""
        found: Dict[str, list] = {}
        for col in self.columns:
            sheet = "" if col.match_column == EVERY_ROW else col.sheet    # repeated beside the page's own rows
            found.setdefault(sheet or self.ratebook_sheet, []).append(col)
        return tuple((sheet, tuple(cols)) for sheet, cols in found.items())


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
        if tab in _OPTIONAL_TABS:
            return                                  # an older Input File: nothing on that tab
        raise InputFileError(f"FCP Input File: the '{tab}' tab is missing.")
    rows = wb[tab].iter_rows(values_only=True)
    first = next(rows, ())
    names = [_text(v) for v in first]
    missing = [h for h in _TABS[tab] if h not in names]
    if missing:
        raise InputFileError(f"FCP Input File, '{tab}' tab: row 1 must have the column heading(s) "
                             f"{', '.join(missing)}. Put the headings back as they were.")
    pos = {h: names.index(h) for h in _TABS[tab] + _OPTIONAL_COLUMNS.get(tab, ()) if h in names}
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
    out = dict(_YES_NO_SETTINGS)                 # a Yes/No row left out (or blank) keeps its default
    for n, rec in _rows(wb, tab):
        name, value = _text(rec["Setting"]), rec["Value"]
        if name in _YES_NO_SETTINGS:
            answer = value if isinstance(value, bool) else _text(value).casefold()
            if answer == "":
                continue
            if answer in (True, "yes", "y", "true"):
                value = True
            elif answer in (False, "no", "n", "false"):
                value = False
            else:
                raise InputFileError(f"FCP Input File, '{tab}' tab, row {n}: {name} must be Yes or No "
                                     f"(found {value!r}).")
        elif name in _NUMBER_SETTINGS:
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
        seen_tabs[tab.lower()] = code
        style = _text(rec.get("ListStyle"))
        if style.casefold() not in _LIST_STYLES:
            raise InputFileError(f"{where}: ListStyle {style!r} is not known. Leave it blank (boxed lines, like IRPM) "
                                 "write Plain (no boxes and no blank rows, like Minimum Premium) or Wording (long "
                                 "lines on the left, values on the right, like PERP Risk Exposure).")
        title_style = _text(rec.get("TitleStyle"))
        if title_style.casefold() not in _TITLE_STYLES:
            raise InputFileError(f"{where}: TitleStyle {title_style!r} is not known. Leave it blank (a blank row "
                                 "between the title and the sub-title) or write Together (the sub-title directly "
                                 "under the title).")
        heading_style = _text(rec.get("HeadingStyle"))
        if heading_style.casefold() not in _HEADING_STYLES:
            raise InputFileError(f"{where}: HeadingStyle {heading_style!r} is not known. Leave it blank (bold column "
                                 "headings), Italic (italic headings that are not bold), Regular (neither bold nor "
                                 "italic) or Open (no boxes around the headings).")
        column_widths = _text(rec.get("ColumnWidths"))
        min_width = 0.0
        widths = ()
        if re.fullmatch(r"\d+(\.\d+)?(\s*,\s*\d+(\.\d+)?)+", column_widths):
            widths = tuple(float(w) for w in column_widths.split(","))
            if not all(1 <= w <= 255 for w in widths):
                raise InputFileError(f"{where}: each width in ColumnWidths must be from 1 to 255.")
            column_widths = ""
        if re.fullmatch(r"\d+(\.\d+)?", column_widths) and 1 <= float(column_widths) <= 255:
            min_width, column_widths = float(column_widths), ""
        if column_widths.casefold() not in _COLUMN_WIDTHS:
            raise InputFileError(f"{where}: ColumnWidths {column_widths!r} is not known. Leave it blank (each column "
                                 "fits its own entries), write Equal (all columns as wide as the widest) or a number from "
                                 "1 to 255 (no column narrower than that).")
        where_column, where_value = _read_where(rec, f"page {code}", where)
        first_page = _text(rec.get("FirstPage")) or "1"
        if not re.fullmatch(r"[1-9]\d{0,3}(\.0)?", first_page):
            raise InputFileError(f"{where}: FirstPage {first_page!r} is not a page number. Leave it blank (the sheet's "
                                 "pages are numbered from 1) or write the number of its first page.")
        headings = (_text(rec.get("LabelHeading")), _text(rec.get("ValueHeading")))
        if bool(headings[0]) != bool(headings[1]):
            raise InputFileError(f"{where}: LabelHeading and ValueHeading (the headings above the two columns of a "
                                 "list page) go together: fill in both, or leave both blank.")
        pages[code] = dict(code=code, tab=tab, title=_text(rec["Title"]), subtitle=_text(rec["Subtitle"]),
                           ratebook_sheet=_text(rec["RatebookSheet"]), columns=[], rows=[], where=where,
                           footer_center=_text(rec.get("FooterCenter")), plain=_LIST_STYLES[style.casefold()],
                           together=_TITLE_STYLES[title_style.casefold()],
                           label_title=title_style.casefold() == "label", first_page=int(float(first_page)),
                           heading_style=_HEADING_STYLES[heading_style.casefold()],
                           equal_widths=_COLUMN_WIDTHS[column_widths.casefold()],
                           where_column=where_column, where_value=where_value, min_width=min_width, widths=widths,
                           list_headings=headings if headings[0] else (), wording=style.casefold() == "wording")
    if not pages:
        raise InputFileError("FCP Input File, 'Rate Pages' tab: there are no rate pages listed.")

    for n, rec in _rows(wb, "Page Columns"):
        where = f"FCP Input File, 'Page Columns' tab, row {n}"
        code = _text(rec["PageCode"])
        if code not in pages:
            raise InputFileError(f"{where}: PageCode {code!r} is not on the 'Rate Pages' tab.")
        if not _text(rec["RatebookColumn"]):
            raise InputFileError(f"{where}: RatebookColumn is empty.")
        align = _text(rec.get("Align"))
        if align.casefold() not in _ALIGNS:
            raise InputFileError(f"{where}: Align {align!r} is not known. Write Left, Center or Right, or leave "
                                 "it blank (centred).")
        if _text(rec.get("RangeTo")) and _read_if_blank(rec.get("IfBlank"), where) is not None:
            raise InputFileError(f"{where}: a column with a RangeTo prints \"and greater\" where the top of the "
                                 "range is blank, so it cannot also have an IfBlank. Clear one of them.")
        range_style = _text(rec.get("RangeStyle"))
        if range_style.casefold() not in ("", "dash") or (range_style and not _text(rec.get("RangeTo"))):
            raise InputFileError(f"{where}: RangeStyle is for a column with a RangeTo. Leave it blank (500 and less, "
                                 "501 - 1,000) or write Dash (0-500, 501-1000).")
        pick_column, pick_value = _read_where(rec, f"a column of page {code}", where)
        pages[code].setdefault("column_blocks", []).append((value_key(_text(rec.get("Block"))), where))
        pages[code]["columns"].append(PageColumn(
            ratebook_column=_text(rec["RatebookColumn"]),
            heading=_text(rec["Heading"]) or _text(rec["RatebookColumn"]),
            number_format=_text(rec["NumberFormat"]) or "General",
            show_only=_read_show_only(rec.get("ShowOnly"), where),
            if_blank=_read_if_blank(rec.get("IfBlank"), where),
            sheet=_text(rec.get("RatebookSheet")),
            group_heading=_text(rec.get("GroupHeading")),
            align=_ALIGNS[align.casefold()],
            row_order=_read_row_order(rec.get("RowOrder"), where),
            print_as=_read_print_as(rec.get("PrintAs"), where),
            range_to=_text(rec.get("RangeTo")),
            match_column=_text(rec.get("MatchColumn")),
            where_column=pick_column, where_value="" if pick_value is None else str(pick_value),
            and_higher=_text(rec.get("AndHigher")),
            range_dash=bool(range_style)))

    for n, rec in _rows(wb, "Page Rows"):
        where = f"FCP Input File, 'Page Rows' tab, row {n}"
        code = _text(rec["PageCode"])
        if code not in pages:
            raise InputFileError(f"{where}: PageCode {code!r} is not on the 'Rate Pages' tab.")
        pages[code]["rows"].append(_read_page_row(rec, pages[code], where))

    layouts, classes = _read_class_layouts(wb, pages), _read_class_list(wb, pages)
    blocks = _read_page_blocks(wb, pages)

    out = []
    for code, p in pages.items():
        where = p.pop("where")
        column_blocks = p.pop("column_blocks", [])
        crossed = [col for col in p["columns"] if col.where_column]
        if crossed and code not in blocks:       # a page of blocks checks each of its tables in _join_blocks
            if len(crossed) == len(p["columns"]) or any(col.sheet for col in p["columns"]) or p["where_column"]:
                raise InputFileError(f"FCP Input File: page {code} is a cross table (WhereColumn on 'Page Columns'). It "
                                     "needs at least one column without a WhereColumn, which names each row, and reads "
                                     "one sheet: no RatebookSheet on its columns and no WhereColumn on 'Rate Pages'.")
        if code in blocks:
            if p["rows"] or code in layouts or code in classes:
                raise InputFileError(f"FCP Input File: page {code} is on the 'Page Blocks' tab, so it cannot also be "
                                     "on 'Page Rows' or the class tabs.")
            if p["where_column"] or p["plain"] or p["list_headings"]:
                raise InputFileError(f"{where}: WhereColumn, ListStyle and LabelHeading are not used by a page of "
                                     f"blocks ('Page Blocks' tab). Clear them for page {code}.")
            joined = _join_blocks(code, blocks[code], p["columns"], column_blocks)
            across = max((len(b.columns) for b in joined if b.kind == "table"), default=2)
            if p["widths"] and len(p["widths"]) < across:
                raise InputFileError(f"{where}: ColumnWidths lists {len(p['widths'])} widths, but a table of page "
                                     f"{code} has {across} columns. List one width for each.")
            out.append(RatePage(**{**p, "columns": (), "rows": (), "blocks": joined}))
            continue
        if p["wording"] and (not p["rows"] or len(p["widths"]) != 2):
            raise InputFileError(f"{where}: ListStyle Wording is for a page of 'Page Rows' lines and needs the widths of "
                                 f"its two columns in ColumnWidths, such as  80, 20. Check page {code}.")
        if p["widths"] and not p["wording"]:
            raise InputFileError(f"{where}: a list of ColumnWidths is only for a page listed on the 'Page Blocks' tab. "
                                 f"Page {code} is not one; write one number or Equal, or leave it blank.")
        for column, (block, column_where) in zip(p["columns"], column_blocks):
            if column.ratebook_column == BLANK_COLUMN:
                raise InputFileError(f"{column_where}: {BLANK_COLUMN} is only for a page listed on the 'Page Blocks' "
                                     f"tab. Page {code} is not; clear it.")
            if column.match_column == EVERY_ROW:
                if (not column.sheet or column.sheet == p["ratebook_sheet"] or column.where_column or column.show_only
                        or column.row_order or column.print_as or column.range_to or column.and_higher
                        or column.if_blank is not None):
                    raise InputFileError(f"{column_where}: a column with MatchColumn {EVERY_ROW} needs a RatebookSheet "
                                         "other than the page's own, and no ShowOnly, IfBlank, RowOrder, PrintAs, "
                                         "RangeTo, WhereColumn or AndHigher.")
            elif column.match_column:
                raise InputFileError(f"{column_where}: MatchColumn is only for a page listed on the 'Page Blocks' "
                                     f"tab (or write {EVERY_ROW} for a sheet that holds one value). Page {code} is "
                                     "not; clear it.")
            if block:
                raise InputFileError(f"{column_where}: Block is only for a page listed on the 'Page Blocks' tab. "
                                     f"Page {code} is not; clear it.")
        if p["columns"] and all(c.match_column == EVERY_ROW for c in p["columns"]):
            raise InputFileError(f"{where}: page {code} needs at least one column read row by row from its "
                                 f"RatebookSheet, beside the {EVERY_ROW} one(s).")
        kinds = [tab for tab, filled in (("'Page Columns'", p["columns"]), ("'Page Rows'", p["rows"]),
                                         ("'Class Page Layout' / 'Class List'", code in layouts or code in classes))
                 if filled]
        if len(kinds) > 1:
            raise InputFileError(f"FCP Input File: page {code} is on more than one kind of tab: {' and '.join(kinds)}. "
                                 "A page is either a ratebook table ('Page Columns'), a list of label | value lines "
                                 "('Page Rows') or class rates ('Class Page Layout' + 'Class List'); keep its rows "
                                 "on one kind only.")
        if not kinds:
            raise InputFileError(f"FCP Input File: page {code} shows nothing. Add its columns on the 'Page Columns' "
                                 "tab (a ratebook table), its lines on the 'Page Rows' tab (label | value lines), or "
                                 "its layout and classes on the 'Class Page Layout' and 'Class List' tabs (class rates).")
        if not p["rows"] and not p["ratebook_sheet"]:
            raise InputFileError(f"{where}: RatebookSheet is empty (which ratebook sheet does page {code} read?).")
        if p["plain"] and not p["rows"]:
            raise InputFileError(f"{where}: ListStyle Plain is only for a page of label | value lines (its lines on "
                                 f"the 'Page Rows' tab). Page {code} is not one; clear its ListStyle.")
        if p["list_headings"] and (not p["rows"] or p["plain"]):
            raise InputFileError(f"{where}: LabelHeading / ValueHeading are only for a boxed page of label | value "
                                 f"lines (its lines on the 'Page Rows' tab, ListStyle blank). Page {code} is not one; "
                                 "clear them.")
        if p["heading_style"] != "bold" and not (p["columns"] or p["list_headings"]):
            raise InputFileError(f"{where}: HeadingStyle is only for a ratebook table page (its columns on the "
                                 "'Page Columns' tab) or a list page with a LabelHeading and ValueHeading. "
                                 f"Page {code} is neither; clear its HeadingStyle.")
        if p["equal_widths"] and not p["columns"]:
            raise InputFileError(f"{where}: ColumnWidths Equal is only for a ratebook table page (its columns on the "
                                 f"'Page Columns' tab). Page {code} is not one; clear its ColumnWidths.")
        if p["min_width"] and not p["columns"]:
            raise InputFileError(f"{where}: a ColumnWidths number is only for a ratebook table page (its columns on "
                                 f"the 'Page Columns' tab). Page {code} is not one; clear its ColumnWidths.")
        if p["where_column"] and not any(not c.sheet or c.sheet == p["ratebook_sheet"] for c in p["columns"]):
            raise InputFileError(f"{where}: WhereColumn / WhereValue pick rows of the RatebookSheet table of a ratebook "
                                 f"table page (its columns on the 'Page Columns' tab). Page {code} has no such table; "
                                 "clear them. (A list page has its own WhereColumn / WhereValue on 'Page Rows'.)")
        grid = None
        if (code in layouts or code in classes) and "\n" in p["subtitle"]:
            raise InputFileError(f"{where}: a page of class rates has a one-line Subtitle. Put further lines of text "
                                 "in 'Text line' rows on the 'Class Page Layout' tab.")
        if code in layouts or code in classes:
            if code not in layouts:
                raise InputFileError(f"FCP Input File: page {code} is on the 'Class List' tab but has no rows on the "
                                     "'Class Page Layout' tab (its headings, coverages and constructions).")
            if code not in classes:
                raise InputFileError(f"FCP Input File: page {code} is on the 'Class Page Layout' tab but has no "
                                     "classes on the 'Class List' tab.")
            grid = ClassGrid(classes=tuple(classes[code]), **layouts[code])
        out.append(RatePage(**{**p, "columns": tuple(p["columns"]), "rows": tuple(p["rows"]), "grid": grid}))
    return tuple(out)


def _read_page_blocks(wb, pages) -> Dict[str, list]:
    """{PageCode: its blocks, top to bottom} from the 'Page Blocks' tab. A table is [block number,
    [(sheet, text)]]: the rows with its Block number, which must follow one another."""
    out: Dict[str, list] = {}
    for n, rec in _rows(wb, "Page Blocks"):
        where = f"FCP Input File, 'Page Blocks' tab, row {n}"
        code, kind, text = _text(rec["PageCode"]), _text(rec["Type"]).casefold(), _text(rec["Text"])
        sheet, column = _text(rec["RatebookSheet"]), _text(rec["RatebookColumn"])
        if code not in pages:
            raise InputFileError(f"{where}: PageCode {code!r} is not on the 'Rate Pages' tab.")
        if kind not in _BLOCK_TYPES:
            raise InputFileError(f"{where}: Type {_text(rec['Type'])!r} is not known. Write Value, Label, Text, "
                                 "Table or Page break.")
        blocks = out.setdefault(code, [])
        if kind == "table":
            block = value_key(_text(rec["Block"]))
            if not block or not sheet:
                raise InputFileError(f"{where}: a Table row needs a Block (the number its columns have on the 'Page "
                                     "Columns' tab) and a RatebookSheet.")
            if blocks and blocks[-1][0] == "table" and blocks[-1][1] == block:
                blocks[-1][2].append((sheet, text))
            elif any(b[0] == "table" and b[1] == block for b in blocks):
                raise InputFileError(f"{where}: the rows of Block {block} must follow one another.")
            else:
                blocks.append(("table", block, [(sheet, text)]))
            continue
        if not text and kind != "page break":
            raise InputFileError(f"{where}: Text is empty.")
        if kind == "text":      # as typed: leading spaces indent a line, a last empty line leaves a blank row
            text = str(rec["Text"]).replace("\r\n", "\n")
        if kind == "value":
            if not sheet or not column:
                raise InputFileError(f"{where}: a Value row needs a RatebookSheet and a RatebookColumn.")
            row = PageRow(label=text, ratebook_sheet=sheet, ratebook_column=column, value=None,
                          number_format=_text(rec["NumberFormat"]) or "General")
            blocks.append(("value", "", PageBlock("value", text, row=row)))
        else:
            if sheet or column:
                raise InputFileError(f"{where}: a {kind.title()} row only prints its Text; clear RatebookSheet and "
                                     "RatebookColumn.")
            styles = {w.strip() for w in _text(rec["Block"]).casefold().split(",") if w.strip()}
            if kind == "text" and styles - {"no gap", "bold"}:
                raise InputFileError(f"{where}: on a Text row, Block is blank, 'No gap' (no blank row above it), "
                                     "'Bold', or both with a comma between them.")
            blocks.append((kind, "", PageBlock(kind, text, tight=kind == "text" and "no gap" in styles,
                                               bold=kind == "text" and "bold" in styles)))
    return out


def _join_blocks(code: str, blocks: list, columns: list, column_blocks: list) -> Tuple[PageBlock, ...]:
    """The page's PageBlocks, each table with the 'Page Columns' rows that carry its Block number."""
    numbers = {b[1] for b in blocks if b[0] == "table"}
    for column, (block, where) in zip(columns, column_blocks):
        if block not in numbers:
            raise InputFileError(f"{where}: page {code} is built from the 'Page Blocks' tab, so this column needs the "
                                 "Block number of one of its Table rows there.")
        if column.group_heading:
            raise InputFileError(f"{where}: a column of a 'Page Blocks' page has no caption; clear GroupHeading.")
        if bool(column.sheet) != bool(column.match_column):
            raise InputFileError(f"{where}: on a 'Page Blocks' page, a column read from another sheet needs both "
                                 "RatebookSheet and MatchColumn (the column of that sheet which names the row, such "
                                 "as Option). Other columns take their sheet from the 'Page Blocks' tab: leave both "
                                 "blank.")
        if column.match_column == EVERY_ROW:
            raise InputFileError(f"{where}: MatchColumn {EVERY_ROW} is not for a 'Page Blocks' page.")
        if column.match_column and (column.show_only or column.row_order or column.print_as or column.range_to
                                    or column.if_blank is not None or column.ratebook_column == TEXT_COLUMN):
            raise InputFileError(f"{where}: a column with a MatchColumn is only looked up; clear its ShowOnly, "
                                 "RowOrder, PrintAs, RangeTo and IfBlank.")
    out = []
    for kind, block, content in blocks:
        if kind != "table":
            out.append(content)
            continue
        mine = tuple(c for c, (b, _) in zip(columns, column_blocks) if b == block)
        if not any(c.ratebook_column not in (TEXT_COLUMN, BLANK_COLUMN) for c in mine):
            raise InputFileError(f"FCP Input File: Block {block} of page {code} has no ratebook columns on the "
                                 "'Page Columns' tab.")
        if any(c.ratebook_column == TEXT_COLUMN for c in mine) and not all(text for _, text in content):
            raise InputFileError(f"FCP Input File, 'Page Blocks' tab: Block {block} of page {code} has a {TEXT_COLUMN} "
                                 "column, so each of its Table rows needs a Text.")
        if any(c.match_column for c in mine) and (mine[0].match_column or mine[0].ratebook_column == TEXT_COLUMN):
            raise InputFileError(f"FCP Input File: Block {block} of page {code} looks values up, so its first column "
                                 "must be the ratebook column that names each row (such as Option).")
        crossed = [c for c in mine if c.where_column]     # a cross table: see FCPRates._cross_table
        if crossed and (any(c.match_column for c in mine)
                        or all(c.where_column or c.ratebook_column in (TEXT_COLUMN, BLANK_COLUMN) for c in mine)):
            raise InputFileError(f"FCP Input File: Block {block} of page {code} is a cross table (WhereColumn on 'Page "
                                 "Columns'). It needs at least one ratebook column without a WhereColumn, which names "
                                 "each row, and no column with a MatchColumn.")
        out.append(PageBlock("table", columns=mine, sources=tuple(content)))
    if out and "page break" in (out[0].kind, out[-1].kind):
        raise InputFileError(f"FCP Input File, 'Page Blocks' tab: a Page break of page {code} must have something "
                             "above it and below it.")
    return tuple(out)


# Each 'Item' of the 'Class Page Layout' tab -> (how many a page has, what must be filled in).
_LAYOUT_ITEMS = {
    "Text line":            ("any",  ("PrintedText",)),
    "Description heading":  ("one",  ("PrintedText",)),
    "Class heading":        ("one",  ("PrintedText", "RatebookName")),
    "Coverage heading":     ("one",  ("PrintedText", "RatebookName")),
    "Construction heading": ("one",  ("PrintedText", "RatebookName")),
    "Rate":                 ("one",  ("RatebookName",)),
    "Missing rate":         ("one",  ("PrintedText",)),
    "Coverage":             ("some", ("PrintedText", "RatebookName")),
    "Construction":         ("some", ("PrintedText", "RatebookName")),
}


def _read_class_layouts(wb, pages) -> Dict[str, dict]:
    """{PageCode: ClassGrid fields, all but the classes} from the 'Class Page Layout' tab."""
    tab = "Class Page Layout"
    names = {name.casefold(): name for name in _LAYOUT_ITEMS}
    found: Dict[str, Dict[str, list]] = {}
    for n, rec in _rows(wb, tab):
        where = f"FCP Input File, '{tab}' tab, row {n}"
        code = _text(rec["PageCode"])
        if code not in pages:
            raise InputFileError(f"{where}: PageCode {code!r} is not on the 'Rate Pages' tab.")
        item = names.get(_text(rec["Item"]).casefold())
        if item is None:
            raise InputFileError(f"{where}: Item {_text(rec['Item'])!r} is not known. Use one of: "
                                 f"{', '.join(_LAYOUT_ITEMS)}.")
        how_many, needed = _LAYOUT_ITEMS[item]
        for column in needed:
            if not _text(rec[column]):
                raise InputFileError(f"{where}: {column} is empty for the {item!r} item.")
        items = found.setdefault(code, {}).setdefault(item, [])
        if how_many == "one" and items:
            raise InputFileError(f"{where}: page {code} already has a {item!r} item in row {items[0]['row']}; "
                                 "keep one.")
        items.append({"row": n, "where": where, "indent": _read_indent(rec["Indent"], where),
                      "printed": _text(rec["PrintedText"]).replace("\r\n", "\n"),
                      "name": _text(value_key(rec["RatebookName"]) if isinstance(rec["RatebookName"], (int, float))
                                    else rec["RatebookName"]),
                      "format": _text(rec["NumberFormat"]) or "General"})

    out = {}
    for code, items in found.items():
        missing = [i for i, (how_many, _) in _LAYOUT_ITEMS.items() if how_many != "any" and i not in items]
        if missing:
            raise InputFileError(f"FCP Input File, '{tab}' tab: page {code} has no {', '.join(missing)} item.")
        one = {name: rows[0] for name, rows in items.items()}
        columns, used = [], {}
        for row in items["Construction"]:
            codes = tuple(dict.fromkeys(value_key(part) for part in re.split(r"[,;\n]", row["name"]) if part.strip()))
            if not codes:
                raise InputFileError(f"{row['where']}: RatebookName must list the construction code(s) of this "
                                     "column, for example  3  or  5, 6.")
            for c in codes:
                if c in used:
                    raise InputFileError(f"{row['where']}: construction {c} is already in row {used[c]}; each "
                                         "construction code belongs to one column.")
                used[c] = row["row"]
            columns.append(RateColumn(row["printed"], codes))
        out[code] = dict(
            text_lines=tuple(TextLine(r["printed"], r["indent"]) for r in items.get("Text line", ())),
            description_heading=one["Description heading"]["printed"],
            class_heading=one["Class heading"]["printed"], class_column=one["Class heading"]["name"],
            coverage_heading=one["Coverage heading"]["printed"], coverage_column=one["Coverage heading"]["name"],
            construction_heading=one["Construction heading"]["printed"],
            construction_column=one["Construction heading"]["name"],
            rate_column=one["Rate"]["name"], number_format=one["Rate"]["format"],
            missing_text=one["Missing rate"]["printed"],
            coverages=tuple(CoverageLine(r["printed"], value_key(r["name"])) for r in items["Coverage"]),
            rate_columns=tuple(columns))
    return out


def _read_indent(raw, where: str) -> int:
    if _text(raw) == "":
        return 0
    n = whole_number(raw)
    if n is None or not 0 <= n <= 100:
        raise InputFileError(f"{where}: Indent must be a whole number from 0 to 100 (found {raw!r}).")
    return n


def _read_class_list(wb, pages) -> Dict[str, list]:
    """{PageCode: [ClassLine, ...]} from the 'Class List' tab, in the order typed. An empty Group
    means the same group as the class above it."""
    tab = "Class List"
    out: Dict[str, list] = {}
    seen: Dict[Tuple[str, str], int] = {}
    for n, rec in _rows(wb, tab):
        where = f"FCP Input File, '{tab}' tab, row {n}"
        code = _text(rec["PageCode"])
        if code not in pages:
            raise InputFileError(f"{where}: PageCode {code!r} is not on the 'Rate Pages' tab.")
        class_code = "" if rec["ClassCode"] is None else value_key(rec["ClassCode"])
        if not class_code:
            raise InputFileError(f"{where}: ClassCode is empty.")
        if (code, class_code) in seen:
            raise InputFileError(f"{where}: class {class_code} is already on page {code}, in row "
                                 f"{seen[code, class_code]}.")
        description = _text(rec["Description"]).replace("\r\n", "\n")
        if not description:
            raise InputFileError(f"{where}: Description is empty for class {class_code}.")
        seen[code, class_code] = n
        lines = out.setdefault(code, [])
        group = _text(rec["Group"]) or (lines[-1].group if lines else "")
        lines.append(ClassLine(group=group, code=class_code, description=description))
    return out


def _read_page_row(rec, page: dict, where: str) -> PageRow:
    """One 'Page Rows' line. Its value is either read from the ratebook (RatebookSheet + RatebookColumn;
    a blank RatebookSheet means the page's own, from the 'Rate Pages' tab; WhereColumn + WhereValue
    pick the row when the sheet has several) or typed in Value: one or the other, never both, so it
    is always clear where a printed number came from."""
    label = _text(rec["Label"])
    sheet, column = _text(rec["RatebookSheet"]), _text(rec["RatebookColumn"])
    value = rec["Value"]
    if isinstance(value, str):
        value = value.strip() or None
    if not label:
        raise InputFileError(f"{where}: Label is empty (the text printed in the left box, e.g. Maximum Credit).")
    if value is not None and (sheet or column):
        raise InputFileError(f"{where}: {label!r} has both a Value and a ratebook sheet/column. Fill in either "
                             "RatebookSheet + RatebookColumn (to read it from the ratebook) or Value (to type it "
                             "in), not both.")
    if value is None:
        if sheet and not column:
            raise InputFileError(f"{where}: RatebookColumn is empty for {label!r} (the column heading its value is "
                                 f"under on the ratebook's '{sheet}' sheet).")
        if not column:
            raise InputFileError(f"{where}: {label!r} has no value. Fill in RatebookSheet + RatebookColumn (to read "
                                 "it from the ratebook) or Value (to type it in).")
        sheet = sheet or page["ratebook_sheet"]
        if not sheet:
            raise InputFileError(f"{where}: RatebookSheet is empty for {label!r} (and page {page['code']} has none "
                                 "on the 'Rate Pages' tab either). Which ratebook sheet is its value in?")
    where_column, where_value = _read_where(rec, repr(label), where)
    if where_column and value is not None:
        raise InputFileError(f"{where}: {label!r} is typed in Value, so it does not need WhereColumn / WhereValue "
                             "(they pick a ratebook row). Clear them, or clear Value to read it from the ratebook.")
    return PageRow(label=label, ratebook_sheet=sheet if value is None else "",
                   ratebook_column=column if value is None else "", value=value,
                   number_format=_text(rec["NumberFormat"]) or "General",
                   where_column=where_column, where_value=where_value)


def _read_where(rec, what: str, where: str) -> Tuple[str, object]:
    """The WhereColumn + WhereValue pair that picks ratebook rows: ("", None) when both are empty.
    A FALSE / TRUE typed in Excel is a True/False cell, not text, so it is kept as it is read."""
    column, value = _text(rec.get("WhereColumn")), rec.get("WhereValue")
    if isinstance(value, str):
        value = value.strip() or None
    if not column and value is None:
        return "", None
    if not column or value is None:
        missing, given = (("WhereColumn", "WhereValue") if not column else ("WhereValue", "WhereColumn"))
        raise InputFileError(f"{where}: {missing} is empty for {what}. WhereColumn (a column heading in the "
                             f"ratebook sheet) and WhereValue (its value in the row to read) go together: fill "
                             f"in both, or clear {given}.")
    if isinstance(value, (datetime, date, time)):
        raise InputFileError(f"{where}: Excel turned the WhereValue for {what} into a date ({value}). "
                             "Format the cell as Text and type it again.")
    return column, value


_RANGE = re.compile(r"(\d+)\s*(?:to|-|\u2013)\s*(\d+)", re.IGNORECASE)


def _read_if_blank(raw, where) -> object:
    """The IfBlank cell: a number or text to print where the ratebook cell is blank; None if empty."""
    if isinstance(raw, str):
        raw = raw.strip() or None
    if isinstance(raw, (datetime, date, time)):
        raise InputFileError(f"{where}: Excel turned the IfBlank value into a date ({raw}). Format the cell as "
                             "Number or Text and type it again.")
    return raw


def _read_row_order(raw, where) -> Tuple[str, ...]:
    """A RowOrder cell: blank (the ratebook's order), or the column's values top to bottom, separated
    by commas, where the word "numbers" stands for every number, smallest first."""
    if isinstance(raw, (datetime, date, time)):
        raise InputFileError(f"{where}: Excel turned the RowOrder entry into a date ({raw}). Format the cell "
                             "as Text and type it again.")
    entries = {}                                   # as compared -> as typed, once each
    for part in re.split(r"[,;\n]", _text(raw)):
        if part.strip():
            entries.setdefault(value_key(part), part.strip())
    return tuple(entries.values())


def _read_print_as(raw, where) -> Tuple[Tuple[str, str], ...]:
    """A PrintAs cell: blank (print the ratebook value), or pairs "ratebook value = printed value"
    separated by commas, e.g. 10000=25000, 25000=50000."""
    pairs = {}                                     # as compared -> (ratebook value, printed value)
    for part in re.split(r"[,;\n]", _text(raw)):
        if not part.strip():
            continue
        value, sign, printed = (t.strip() for t in part.partition("="))
        if not (value and sign and printed):
            raise InputFileError(f"{where}: PrintAs entry {part.strip()!r} is not understood. Write each one as "
                                 "ratebook value = printed value, separated by commas, with no commas inside a "
                                 "number, for example 10000=25000, 25000=50000.")
        if value_key(value) in pairs:
            raise InputFileError(f"{where}: PrintAs lists {value} twice.")
        pairs[value_key(value)] = (value, printed)
    return tuple(pairs.values())


def _read_show_only(raw, where) -> Optional[ShowOnly]:
    """A ShowOnly cell: blank (every row), or entries separated by commas, where an entry is
    one value (31, 00, Frame) or a range of whole numbers (31 to 38)."""
    if isinstance(raw, (datetime, date, time)):
        raise InputFileError(f"{where}: Excel turned the ShowOnly entry into a date ({raw}). Write a range "
                             "with 'to', for example 31 to 38, or format the cell as Text first.")
    if isinstance(raw, (int, float)) and not isinstance(raw, bool):
        return ShowOnly(text=value_key(raw), values=frozenset({value_key(raw)}), ranges=())
    text = _text(raw)
    if not text:
        return None
    values, ranges = set(), []
    for part in re.split(r"[,;\n]", text):
        part = part.strip()
        if not part:
            continue
        m = _RANGE.fullmatch(part)
        if m:
            lo, hi = int(m.group(1)), int(m.group(2))
            if lo > hi:
                raise InputFileError(f"{where}: in ShowOnly, the range {part!r} runs backwards. "
                                     f"Write the smaller number first ({hi} to {lo}).")
            ranges.append((lo, hi))
        else:
            values.add(value_key(part))
    if not values and not ranges:
        return None
    return ShowOnly(text=text, values=frozenset(values), ranges=tuple(ranges))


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
