"""
fcp_config.py
=============
Reads "FCP/FCP Input File.xlsx": the file a non-technical person edits to change the Farm
Commercial Property (Farm CP) rate pages. It holds the fonts and margins, the header and
footer text, the list of rate pages (tab name, title, sub-title, ratebook sheet), and what
each page shows, which is one of:
  - the columns of one ratebook table ('Page Columns', optionally only some of its rows);
  - a short list of "label | value" lines, each value read from its own ratebook sheet or
    typed in ('Page Rows', e.g. the IRPM page);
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
}
# Columns a tab may have but need not, and tabs the file may leave out: an older Input File
# without them still works.
_OPTIONAL_COLUMNS = {
    "Rate Pages":   ("FooterCenter",),
    "Page Columns": ("ShowOnly",),
}
_OPTIONAL_TABS = ("Page Rows", "Class Page Layout", "Class List")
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


@dataclass(frozen=True)
class PageRow:
    """One "label | value" line of a list page (the 'Page Rows' tab), e.g. Maximum Credit | -50%."""
    label: str                # printed in the left box, e.g. "Maximum Credit"
    ratebook_sheet: str       # where the value is read ("" when it is typed in)
    ratebook_column: str      # the column heading above it in that sheet ("" when typed in)
    value: object             # the value typed on the Input File (None when read from the ratebook)
    number_format: str        # Excel number format of the value ("General" if left blank)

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
class RatePage:
    code: str                 # short key that links the tabs, e.g. "LCM"
    tab: str                  # sheet tab name in the rate-page workbook (also printed in the footer)
    title: str                # first line, bold and underlined
    subtitle: str             # line under the title ("" = none: the table moves up a row)
    ratebook_sheet: str       # sheet read from the NWAG ratebook ("" allowed for a list page)
    columns: Tuple[PageColumn, ...]          # a table page: its columns ('Page Columns' tab) ...
    rows: Tuple[PageRow, ...] = ()           # ... or a list page: its lines ('Page Rows' tab) ...
    grid: Optional[ClassGrid] = None         # ... or a class page ('Class Page Layout' + 'Class List' tabs)
    footer_center: str = ""                  # this page's own bottom-middle text ("" = the usual one)

    @property
    def is_list(self) -> bool:
        """A page of "label | value" lines (no column headings) rather than a ratebook table."""
        return bool(self.rows)

    @property
    def sheets(self) -> Tuple[str, ...]:
        """Every ratebook sheet the page reads (none for a list page whose values are all typed in)."""
        if self.is_list:
            return tuple(dict.fromkeys(r.ratebook_sheet for r in self.rows if not r.typed))
        return (self.ratebook_sheet,)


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
        pages[code] = dict(code=code, tab=tab, title=_text(rec["Title"]), subtitle=_text(rec["Subtitle"]),
                           ratebook_sheet=_text(rec["RatebookSheet"]), columns=[], rows=[], where=where,
                           footer_center=_text(rec.get("FooterCenter")))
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
            number_format=_text(rec["NumberFormat"]) or "General",
            show_only=_read_show_only(rec.get("ShowOnly"), where)))

    for n, rec in _rows(wb, "Page Rows"):
        where = f"FCP Input File, 'Page Rows' tab, row {n}"
        code = _text(rec["PageCode"])
        if code not in pages:
            raise InputFileError(f"{where}: PageCode {code!r} is not on the 'Rate Pages' tab.")
        pages[code]["rows"].append(_read_page_row(rec, pages[code], where))

    layouts, classes = _read_class_layouts(wb, pages), _read_class_list(wb, pages)

    out = []
    for code, p in pages.items():
        where = p.pop("where")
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
        grid = None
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
    a blank RatebookSheet means the page's own, from the 'Rate Pages' tab) or typed in Value: one or the
    other, never both, so it is always clear where a printed number came from."""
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
    return PageRow(label=label, ratebook_sheet=sheet if value is None else "",
                   ratebook_column=column if value is None else "", value=value,
                   number_format=_text(rec["NumberFormat"]) or "General")


_RANGE = re.compile(r"(\d+)\s*(?:to|-|\u2013)\s*(\d+)", re.IGNORECASE)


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
