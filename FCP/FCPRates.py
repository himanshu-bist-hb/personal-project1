# ==============================================================================
# FCPRates.py  —  Farm Commercial Property (Farm CP) rate-page engine
# ------------------------------------------------------------------------------
# Turns an opened NWAG ratebook into the rate-page workbook (an openpyxl object,
# not yet saved). WHAT each page shows comes from the FCP Input File (see
# fcp_config.py): this module only reads the ratebook and lays the pages out.
# Saving, file names and the PDF are in FCPRatePages.py.
#
# Every page has the same layout as the Commercial Property (CP) pages:
#     row 1   TITLE                    bold, underlined
#     row 2   (blank)
#     row 3   Sub-title                (a page without one moves the table up a row)
#     row 4   column headings          bold (italic if HeadingItalic), boxed, centred
#     row 5+  the table                boxed, centred, flush left on the page
# with the same header, footer, fonts and margins (all set in the Input File).
#
# A page may show only some of its ratebook table's rows (ShowOnly on the Input
# File's 'Page Columns' tab). What was left out, and any value the number format
# would round, is reported back as a note so nothing is dropped silently.
#
# A list page (the Input File's 'Page Rows' tab, e.g. IRPM) has no column
# headings: its lines are "label | value", two boxed, centred cells, starting
# where the headings would be. Each value comes from its own ratebook sheet
# (the one value under its column) or is typed on the Input File; a typed value
# is reported in the notes on every run, so it is not forgotten when it changes.
#
# A class page (the 'Class Page Layout' + 'Class List' tabs, e.g. 85. Basic Group
# I Class Loss Costs) prints one block per class, a line per coverage, a column
# per construction, under group headings, all on one printed page. A rate the
# ratebook does not have prints as the "Missing rate" text (NA). Every ratebook
# row of a listed class is either printed or reported in the notes.
#
# To add a rate page that is a plain ratebook table, a list of values or a page
# of class rates: add it to the Input File, no code. A page that needs calculations would get its own
# build function here, called from build_workbook().
# ==============================================================================

import logging
import re
from dataclasses import dataclass
from datetime import date
from typing import Callable, Dict, Iterable, List, Optional, Tuple

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.styles.borders import Border, Side
from openpyxl.utils import get_column_letter

from config.constants import (DATE_FMT, DETAIL_DATE_COL, DETAIL_DATE_ROW, DETAIL_SHEET,
                              DETAIL_STATE_COL, DETAIL_STATE_ROW, STATE_ABBREVIATIONS)
from CP.CPRates import _text_px, _widen_print_area_for_titles      # same text measuring / print-area rule as CP
from .fcp_config import ClassGrid, FCPConfig, PageRow, RateColumn, RatePage, value_key, whole_number

logger = logging.getLogger(__name__)

TITLE_ROW, SUBTITLE_ROW = 1, 3                      # row 2 is the blank spacer
_HEADER_SEARCH_ROWS = 40                            # how far down a ratebook sheet to look for the headings
_FOOTER_LINE_INCHES = 0.14                          # one 8pt footer line, with leading (as CP)
_PAPER_INCHES = (8.5, 11.0)                         # portrait letter
_SMALLEST_PRINT = 0.5                               # below this print scale a one-page table is hard to read


def heading_row(page: RatePage) -> int:
    """Row of the column headings (a list page's first line, as it has no headings): under the
    sub-title, or in its place when the page has none (so the table is always one blank row
    below the text above it)."""
    return SUBTITLE_ROW + 1 if page.subtitle else SUBTITLE_ROW


def note(notes: Optional[List[dict]], level: str, text: str) -> None:
    """Something the person running the build should see ("info" or "warning")."""
    if notes is not None:
        notes.append({"level": level, "text": text})
    (logger.warning if level == "warning" else logger.info)(text)


@dataclass(frozen=True)
class RatebookInfo:
    state: str                # "Vermont"
    state_abb: str            # "VT"
    effective: date


# ==============================================================================
#  READING THE RATEBOOK
# ==============================================================================

def get_rate_book_info(ratebook: pd.ExcelFile) -> RatebookInfo:
    """State and effective date from the ratebook's 'Rate Book Details' sheet (same cells as BA / CP)."""
    if DETAIL_SHEET not in ratebook.sheet_names:
        raise ValueError(f"The ratebook has no '{DETAIL_SHEET}' sheet, so its state and effective date "
                         "cannot be read. Is this the NWAG Farm Commercial Property ratebook?")
    details = pd.read_excel(ratebook, sheet_name=DETAIL_SHEET)     # read exactly as BA / CP read it
    try:
        state = str(details.iloc[DETAIL_STATE_ROW, DETAIL_STATE_COL]).strip()
        raw_date = details.iloc[DETAIL_DATE_ROW, DETAIL_DATE_COL]
    except IndexError:
        raise ValueError(f"The '{DETAIL_SHEET}' sheet is shorter than expected; "
                         "the state and effective date could not be read.") from None
    if state not in STATE_ABBREVIATIONS:
        raise ValueError(f"'{DETAIL_SHEET}' lists an unrecognized state: {state!r}.")
    effective = pd.to_datetime(raw_date, errors="coerce")
    if pd.isna(effective):
        raise ValueError(f"'{DETAIL_SHEET}' has no readable effective date (found {raw_date!r}).")
    return RatebookInfo(state, STATE_ABBREVIATIONS[state], effective.date())


def missing_sheets(ratebook, pages: Iterable[RatePage]) -> List[Tuple[str, str]]:
    """(page tab, ratebook sheet) for every sheet a page reads that this ratebook does not have.
    ratebook: the opened ratebook, or just its sheet names (the app has those from inspect_ratebook)."""
    names = set(getattr(ratebook, "sheet_names", ratebook))
    return [(p.tab, sheet) for p in pages for sheet in p.sheets if sheet not in names]


def _clean(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if hasattr(v, "item"):                    # numpy number -> plain Python number
        v = v.item()
    if isinstance(v, str):
        v = v.strip()
        return v or None
    return v


_PLAIN_NUMBER = re.compile(r"-?(0|[1-9]\d*)(\.\d+)?")     # "31", "0.98"; not "00" or "05401"


def _as_number(v, number_format: str):
    """A number the ratebook holds as text ("31", "0.98") as a real number, so its NumberFormat
    applies and Excel does not flag it. Codes with a leading zero ("00") and Text ("@") columns
    stay as they are."""
    if isinstance(v, str) and number_format != "@" and _PLAIN_NUMBER.fullmatch(v):
        return float(v) if "." in v else int(v)
    return v


def read_table(ratebook: pd.ExcelFile, page: RatePage, notes: Optional[List[dict]] = None) -> pd.DataFrame:
    """The page's columns from its ratebook sheet, headed with the rate-page headings.

    The heading row is found by name (the row that has every RatebookColumn), so it does not
    matter how many description rows the ratebook has above the table. A column with a ShowOnly
    keeps only the rows it lists; what it leaves out goes into notes."""
    where = f"the '{page.ratebook_sheet}' sheet (for the {page.tab} page)"
    raw = pd.read_excel(ratebook, sheet_name=page.ratebook_sheet, header=None, dtype=object)
    wanted = [c.ratebook_column for c in page.columns]
    i, positions = _find_columns(raw, wanted, where, "Page Columns")
    rows = [[_as_number(_clean(v), col.number_format) for v, col in zip(r, page.columns)]
            for r in raw.iloc[i + 1:, positions].itertuples(index=False)]
    rows = [r for r in rows if any(v is not None for v in r)]
    if not rows:
        raise ValueError(f"There are no values under the column(s) {', '.join(wanted)} in {where}.")
    rows = _show_only(rows, page, where, notes)
    return pd.DataFrame(rows, columns=[c.heading for c in page.columns], dtype=object)


def _show_only(rows, page: RatePage, where: str, notes: Optional[List[dict]]):
    """The rows every ShowOnly of the page keeps. Says which values were left out, and which
    listed values the ratebook does not have (a code missing from the rate page must be seen)."""
    for c, col in enumerate(page.columns):
        rule = col.show_only
        if rule is None:
            continue
        keep = [r[c] is not None and rule.keeps(r[c]) for r in rows]
        kept = [r for r, k in zip(rows, keep) if k]
        if not kept:
            raise ValueError(f"None of the rows in {where} matches ShowOnly '{rule.text}' for the "
                             f"{col.ratebook_column} column (FCP Input File, 'Page Columns' tab). "
                             "Check the values listed there against the ratebook.")
        dropped = [r[c] for r, k in zip(rows, keep) if not k]
        if dropped:
            shown = ", ".join("(blank)" if v is None else str(v) for v in dropped[:12])
            more = f" and {len(dropped) - 12} more" if len(dropped) > 12 else ""
            note(notes, "info", f"{page.tab}: left out {col.heading} {shown}{more} "
                                f"(the page shows only {rule.text}, as set on the Input File's 'Page Columns' tab).")
        have = {value_key(r[c]) for r in kept}
        absent = sorted((v for v in rule.listed() if value_key(v) not in have),
                        key=lambda v: (whole_number(v) is None, whole_number(v) or 0, v))
        if absent:
            note(notes, "warning", f"{page.tab}: the Input File lists {col.heading} {', '.join(absent)}, "
                                   f"but the ratebook's '{page.ratebook_sheet}' sheet has no such row.")
        rows = kept
    return rows


def _find_columns(raw: pd.DataFrame, wanted: List[str], where: str, input_tab: str) -> Tuple[int, List[int]]:
    """(heading row, position of each wanted column) in a ratebook sheet read without headers.
    The heading row is the first one that has every wanted name, so the description rows above
    a ratebook table ('Code', 'Policy Line', ...) do not matter."""
    for i in range(min(len(raw), _HEADER_SEARCH_ROWS)):
        names = [str(_clean(v) or "") for v in raw.iloc[i]]
        if all(w in names for w in wanted):
            return i, [names.index(w) for w in wanted]
    raise ValueError(f"Could not find the column(s) {', '.join(wanted)} in {where}. "
                     f"Check the {'RatebookName' if input_tab == 'Class Page Layout' else 'RatebookColumn'} "
                     f"entries on the FCP Input File's '{input_tab}' tab.")


def read_list(ratebook: pd.ExcelFile, page: RatePage,
              notes: Optional[List[dict]] = None) -> List[Tuple[PageRow, object]]:
    """A list page's lines: (its Input File row, the value to print). A typed value is reported in
    notes on every run, so a value that is not in the ratebook is never updated by accident."""
    sheets: Dict[str, pd.DataFrame] = {}            # a sheet two lines share is read once
    lines = []
    for row in page.rows:
        if row.typed:
            value = _as_number(_clean(row.value), row.number_format)
            note(notes, "info", f"{page.tab}: {row.label} is {_shown(value, row.number_format)}, typed on the "
                                "Input File's 'Page Rows' tab (not read from the ratebook). Check it is still right.")
        else:
            value = _read_one_value(ratebook, page, row, sheets)
        lines.append((row, value))
    return lines


def _read_one_value(ratebook: pd.ExcelFile, page: RatePage, row: PageRow, sheets: Dict[str, pd.DataFrame]):
    """The value under row.ratebook_column in its ratebook sheet. Such a sheet holds one value
    (IRPMMaximumCredit: Constant Y, MaximumCredit -50); if it holds different values the page
    could print the wrong one, so that stops the build instead of guessing."""
    where = f"the '{row.ratebook_sheet}' sheet (for {row.label} on the {page.tab} page)"
    if row.ratebook_sheet not in sheets:
        sheets[row.ratebook_sheet] = pd.read_excel(ratebook, sheet_name=row.ratebook_sheet, header=None, dtype=object)
    raw = sheets[row.ratebook_sheet]
    i, (pos,) = _find_columns(raw, [row.ratebook_column], where, "Page Rows")
    values = [_as_number(_clean(v), row.number_format) for v in raw.iloc[i + 1:, pos]]
    values = [v for v in values if v is not None]
    if not values:
        raise ValueError(f"There is no value under {row.ratebook_column} in {where}.")
    distinct = list(dict.fromkeys(values))
    if len(distinct) > 1:
        raise ValueError(f"{where[0].upper()}{where[1:]} has {len(distinct)} different values under "
                         f"{row.ratebook_column} ({', '.join(str(v) for v in distinct[:6])}), but the page prints "
                         f"one. Check the ratebook, or the RatebookSheet / RatebookColumn on the FCP Input File's "
                         "'Page Rows' tab.")
    return distinct[0]


def _some(items: Iterable, limit: int = 12) -> str:
    """"9110, 9120 and 3 more": a list for a message, kept short."""
    items = [str(i) for i in items]
    return ", ".join(items[:limit]) + (f" and {len(items) - limit} more" if len(items) > limit else "")


def read_class_rates(ratebook: pd.ExcelFile, page: RatePage,
                     notes: Optional[List[dict]] = None) -> Dict[Tuple[str, str, RateColumn], object]:
    """{(class code, coverage code, rate column): rate} for a class page. A combination the ratebook
    does not have is simply not in it (the page prints "NA" there). Two different rates for one
    printed cell stop the build: the page could only show one of them, and it might be the wrong one."""
    grid = page.grid
    where = f"the '{page.ratebook_sheet}' sheet (for the {page.tab} page)"
    raw = pd.read_excel(ratebook, sheet_name=page.ratebook_sheet, header=None, dtype=object)
    wanted = [grid.class_column, grid.coverage_column, grid.construction_column, grid.rate_column]
    i, positions = _find_columns(raw, wanted, where, "Class Page Layout")

    found: Dict[Tuple[str, str, str], List[object]] = {}        # (class, coverage, construction) -> its different rates
    spelled: Dict[str, str] = {}                                # coverage as compared -> as the ratebook writes it
    for row in raw.iloc[i + 1:, positions].itertuples(index=False):
        class_code, coverage, construction, rate = (_clean(v) for v in row)
        rate = _as_number(rate, grid.number_format)
        if class_code is None or rate is None:                  # a row without a rate is a rate that is not there
            continue
        rates = found.setdefault((value_key(class_code), value_key(coverage), value_key(construction)), [])
        spelled.setdefault(value_key(coverage), str(coverage))
        if rate not in rates:
            rates.append(rate)

    cells, partly = {}, {}
    for cls in grid.classes:
        for cov in grid.coverages:
            for col in grid.rate_columns:
                by_code = {c: found[cls.code, cov.code, c] for c in col.codes if (cls.code, cov.code, c) in found}
                distinct = list(dict.fromkeys(r for rates in by_code.values() for r in rates))
                if len(distinct) > 1:
                    detail = "; ".join(f"construction {c}: {', '.join(str(r) for r in rates)}" for c, rates in by_code.items())
                    fix = (f" If constructions {' and '.join(col.codes)} now have their own rates, give each its own "
                           "row on the Input File's 'Class Page Layout' tab.") if len(by_code) > 1 else ""
                    raise ValueError(f"{where[0].upper()}{where[1:]} has different rates for class {cls.code}, "
                                     f"{cov.label} ({detail}), but the page prints one in its "
                                     f"{_one_line(col.heading)} column. Check the ratebook.{fix}")
                if distinct:
                    cells[cls.code, cov.code, col] = distinct[0]
                    for c in col.codes:
                        if c not in by_code:
                            partly.setdefault((col, c), []).append(cls.code)
    if not cells:
        raise ValueError(f"None of the classes on the FCP Input File's 'Class List' tab has a rate in {where}. "
                         "Check the class codes there, and the RatebookName entries on the 'Class Page Layout' tab.")
    _class_notes(page, found, spelled, cells, partly, notes)
    return cells


def _class_notes(page: RatePage, found, spelled, cells, partly, notes: Optional[List[dict]]) -> None:
    """What a reader of a class page cannot see from the page itself: classes or rates the ratebook
    has that are not printed, listed classes or columns it has nothing for."""
    grid = page.grid
    listed = {c.code for c in grid.classes}
    empty = [c.code for c in grid.classes if not any(key[0] == c.code for key in cells)]
    if empty:
        note(notes, "warning", f"{page.tab}: the ratebook has no rate for class {_some(empty)}, so every value there "
                               f"prints as {grid.missing_text}. If the class was withdrawn, remove it from the Input "
                               "File's 'Class List' tab.")
    for col in grid.rate_columns:
        if not any(key[2] == col for key in cells):
            note(notes, "warning", f"{page.tab}: the whole {_one_line(col.heading)} column prints as "
                                   f"{grid.missing_text}: the ratebook has no construction {' or '.join(col.codes)} "
                                   "rate for these classes.")
    # Company classes are numbered alike (9110 ... 9920), the bureau's are not: an unlisted one is probably new.
    alike = {(code[:1], len(code)) for code in listed}
    extra = sorted({cls for cls, _, _ in found if cls not in listed and (cls[:1], len(cls)) in alike})
    if extra:
        note(notes, "warning", f"{page.tab}: the ratebook also has rates for class {_some(extra)}, numbered like this "
                               "page's classes but not on the page. If they belong there, add them to the Input "
                               "File's 'Class List' tab.")
    coverages = {c.code for c in grid.coverages}
    constructions = {c for col in grid.rate_columns for c in col.codes}
    unused = sorted({(cov, con) for cls, cov, con in found
                     if cls in listed and (cov not in coverages or con not in constructions)})
    if unused:
        which = _some([f"{spelled[cov]} / construction {con}" for cov, con in unused], 6)
        note(notes, "warning", f"{page.tab}: the ratebook has rates for these classes that the page has no place for: "
                               f"{which}. If they should print, add them to the Input File's 'Class Page Layout' tab.")
    seen = {con for cls, _, con in found if cls in listed}
    for (col, code), classes in partly.items():
        if code in seen:                # in the ratebook for some of the classes only: may be a gap in it
            note(notes, "warning", f"{page.tab}: the {_one_line(col.heading)} column covers constructions "
                                   f"{' and '.join(col.codes)}, but the ratebook has no construction {code} rate for "
                                   f"class {_some(dict.fromkeys(classes))}; the rate of the other one is printed.")


def _one_line(text: str) -> str:
    return " ".join(text.split())


# ==============================================================================
#  WRITING THE WORKBOOK
# ==============================================================================

def build_workbook(ratebook: pd.ExcelFile, info: RatebookInfo, pages: Iterable[RatePage], cfg: FCPConfig,
                   progress: Optional[Callable[[str], None]] = None,
                   notes: Optional[List[dict]] = None) -> Workbook:
    """Index sheet + one sheet per page, in the Input File's order. notes (a list) collects
    what the person running the build should know: rows left out, values the format rounds."""
    say = progress or (lambda _msg: None)
    wb = Workbook()
    wb.active.title = "Index"
    for page in pages:
        say(f"Building {page.tab}")
        try:
            read, write = ((read_class_rates, write_class_page) if page.grid else
                           (read_list, write_list_page) if page.is_list else (read_table, write_page))
            content = read(ratebook, page, notes)
        except ValueError:
            raise
        except Exception as exc:                            # unexpected: still say which page
            raise ValueError(f"Could not read the {page.tab} page from the ratebook: {exc}") from exc
        ws = wb.create_sheet(page.tab)
        write(ws, page, content, cfg, notes)
        page_setup(ws, page, info, cfg)
        if page.grid:
            _check_print_size(ws, page, notes)
    _fill_index(wb, cfg)
    wb.active = wb["Index"]
    return wb


def write_page(ws, page: RatePage, table: pd.DataFrame, cfg: FCPConfig,
               notes: Optional[List[dict]] = None) -> None:
    """Title, sub-title and the boxed table (see the layout at the top of this file)."""
    s = _styles(cfg)
    _write_titles(ws, page, s)
    top = heading_row(page)
    widths = []
    for c, col in enumerate(page.columns, start=1):
        cell = ws.cell(top, c, col.heading)
        cell.font, cell.border, cell.alignment = s["heading"], s["box"], s["center"]
        longest = len(col.heading)
        values = list(table.iloc[:, c - 1])
        for r, value in enumerate(values, start=top + 1):
            cell = ws.cell(r, c, value)
            cell.font, cell.border, cell.alignment = s["font"], s["box"], s["center"]
            cell.number_format = col.number_format
            longest = max(longest, len(_shown(value, col.number_format)))
        widths.append(longest)
        _check_format(notes, page, f"the {col.heading} column's", values, col.number_format, "Page Columns")
    for c, longest in enumerate(widths, start=1):          # same column-width rule as the CP pages
        ws.column_dimensions[get_column_letter(c)].width = _width(longest)


def write_list_page(ws, page: RatePage, lines: List[Tuple[PageRow, object]], cfg: FCPConfig,
                    notes: Optional[List[dict]] = None) -> None:
    """Title, sub-title and the "label | value" lines, as on the filed IRPM page: two boxed
    columns, both centred, no headings, starting one blank row below the text above.
    The two columns are the same width (as on the filed page), wide enough for the longest entry."""
    s = _styles(cfg)
    _write_titles(ws, page, s)
    longest = 0
    for r, (row, value) in enumerate(lines, start=heading_row(page)):
        label, cell = ws.cell(r, 1, row.label), ws.cell(r, 2, value)
        for c in (label, cell):
            c.font, c.border, c.alignment = s["font"], s["box"], s["center"]
        cell.number_format = row.number_format
        longest = max(longest, len(row.label), len(_shown(value, row.number_format)))
        _check_format(notes, page, f"{row.label}'s", [value], row.number_format, "Page Rows",
                      source="the Input File" if row.typed else "the ratebook")
    for c in ("A", "B"):
        ws.column_dimensions[c].width = _width(longest)


def class_heading_rows(page: RatePage) -> Tuple[int, int]:
    """(first, last) row of a class page's column headings: right under the title, the sub-title and
    the text lines. One row for the heading across the constructions, then the headings themselves."""
    first = TITLE_ROW + bool(page.subtitle) + len(page.grid.text_lines) + 1
    return first, first + max(len(c.heading.split("\n")) for c in page.grid.rate_columns)


def write_class_page(ws, page: RatePage, rates: Dict[Tuple[str, str, RateColumn], object], cfg: FCPConfig,
                     notes: Optional[List[dict]] = None) -> None:
    """The class page as filed: title, bold sub-title and text lines with no blank rows between, then
    a box per class (description and code once, a line per coverage), grouped under bold headings."""
    grid, s = page.grid, _styles(cfg)
    size = cfg.formatting["FontSize"]
    line = round(size * 1.275, 2)                       # height of one text line (12.75 for 10 point)
    top_center = Alignment(horizontal="center", vertical="top", wrap_text=True)
    low_center = Alignment(horizontal="center", vertical="bottom", wrap_text=True)
    last_col = 3 + len(grid.rate_columns)

    def put(r, c, value, font, alignment, to_row=None, to_col=None, number_format=None):
        """One boxed cell, merged down/across to (to_row, to_col) if given."""
        cell = ws.cell(r, c, value)
        cell.font, cell.alignment, cell.border = font, alignment, s["box"]
        if number_format:
            cell.number_format = number_format
        if (to_row or r, to_col or c) != (r, c):
            ws.merge_cells(start_row=r, start_column=c, end_row=to_row or r, end_column=to_col or c)

    # Title, sub-title and text lines
    ws.sheet_view.showGridLines = False
    above = [(page.title or None, s["title"], 0)]
    if page.subtitle:
        above.append((page.subtitle, Font(name=s["font"].name, size=size, bold=True), 0))
    above += [(t.text, s["font"], t.indent) for t in grid.text_lines]
    for r, (text, font, indent) in enumerate(above, start=TITLE_ROW):
        cell = ws.cell(r, 1, text)
        cell.font, cell.alignment = font, Alignment(horizontal="left", vertical="bottom", indent=indent)

    # Column headings
    first, last = class_heading_rows(page)
    for c, heading in enumerate((grid.description_heading, grid.class_heading, grid.coverage_heading), start=1):
        put(first, c, heading, s["font"], low_center, to_row=last)
    put(first, 4, grid.construction_heading, s["font"], s["center"], to_col=last_col)
    for c, col in enumerate(grid.rate_columns, start=4):
        put(first + 1, c, col.heading, s["font"], low_center, to_row=last)

    # One block per class, a heading whenever the group changes
    r, group, n = last + 1, "", len(grid.coverages)
    heights = {}
    side = s["box"].left
    for cls in grid.classes:
        if cls.group != group:
            put(r, 1, cls.group, Font(name=s["font"].name, size=size, bold=True), s["left"], to_col=last_col)
            r, group = r + 1, cls.group
        put(r, 1, cls.description, s["font"], top_center, to_row=r + n - 1)
        put(r, 2, _as_number(cls.code, "General"), s["font"], top_center, to_row=r + n - 1)
        for k, cov in enumerate(grid.coverages):
            values = [cov.label] + [rates.get((cls.code, cov.code, col), grid.missing_text) for col in grid.rate_columns]
            for c, value in enumerate(values, start=3):
                cell = ws.cell(r + k, c, value)
                cell.font, cell.alignment = s["font"], s["left"] if c == 3 else s["center"]
                cell.border = Border(left=side, right=side, top=side if k == 0 else None,      # no line between
                                     bottom=side if k == n - 1 else None)                      # the coverages
                if c > 3:
                    cell.number_format = grid.number_format
        lines = len(cls.description.split("\n"))
        if lines > n:                                   # a long description needs more room than its coverages
            heights.update({r + k: line * lines / n for k in range(n)})
        r += n

    for row in range(1, r):
        ws.row_dimensions[row].height = heights.get(row, line)
    _check_format(notes, page, "the rates'", list(dict.fromkeys(rates.values())), grid.number_format, "Class Page Layout")

    # Widths: the widest line of text in each column; the construction columns are all alike
    def width(texts) -> float:
        px = max(_text_px(t, False, size) for text in texts for t in str(text).split("\n"))
        return round((px * 1.06 + 8) / 7, 2)            # 7 pixels to a unit of column width
    shown = [_shown(v, grid.number_format) for v in rates.values()] + [grid.missing_text]
    widths = [width([grid.description_heading] + [c.description for c in grid.classes]),
              width([grid.class_heading] + [c.code for c in grid.classes]),
              width([grid.coverage_heading] + [c.label for c in grid.coverages])]
    widths += [width([c.heading for c in grid.rate_columns] + shown)] * len(grid.rate_columns)
    for c, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(c)].width = w


def _class_page_last_column(ws, page: RatePage) -> int:
    """Last column to print: the table's, or further if a line above the table is wider than it.
    (The CP helper the other pages use would measure a three-line heading as one long line.)"""
    col = 3 + len(page.grid.rate_columns)
    have = sum(ws.column_dimensions[get_column_letter(c)].width * 7 + 5 for c in range(1, col + 1))
    need = 0
    for r in range(TITLE_ROW, class_heading_rows(page)[0]):
        cell = ws.cell(r, 1)
        need = max(need, _text_px(str(cell.value or ""), bool(cell.font.b), cell.font.sz) * 1.06 + 17 * cell.alignment.indent)
    while have < need:
        col, have = col + 1, have + 64                  # an empty column is 64 pixels wide
    return col


def _check_print_size(ws, page: RatePage, notes: Optional[List[dict]]) -> None:
    """A class page always prints on one page, as filed. Say so when that makes it too small to read."""
    m = ws.page_margins
    wide = sum(d.width * 7 + 5 for d in ws.column_dimensions.values()) / 96
    tall = sum(d.height or 0 for d in ws.row_dimensions.values()) / 72
    scale = min((_PAPER_INCHES[0] - m.left - m.right) / wide, (_PAPER_INCHES[1] - m.top - m.bottom) / tall)
    if scale < _SMALLEST_PRINT:
        note(notes, "warning", f"{page.tab}: the table has {len(page.grid.classes)} classes and is printed on one page "
                               f"at about {scale:.0%} of its size, which may be too small to read. Consider a second "
                               "page: another row on the Input File's 'Rate Pages' tab with some of the classes.")


def _styles(cfg: FCPConfig) -> Dict[str, object]:
    """Fonts, the box border and alignments every FCP page uses (from the Input File)."""
    f = cfg.formatting
    side = Side(border_style="thin", color="FF" + f["BorderColor"])
    return {"font": Font(name=f["FontName"], size=f["FontSize"]),
            "heading": Font(name=f["FontName"], size=f["FontSize"], bold=True, italic=bool(f.get("HeadingItalic"))),
            "title": Font(name=f["FontName"], size=f["FontSize"], bold=True, underline="single"),
            "box": Border(left=side, right=side, top=side, bottom=side),
            "left": Alignment(horizontal="left", vertical="bottom"),
            "center": Alignment(horizontal="center", vertical="bottom")}


def _write_titles(ws, page: RatePage, s: Dict[str, object]) -> None:
    """Row 1 the title (bold, underlined), row 3 the sub-title if any; no gridlines."""
    ws.sheet_view.showGridLines = False
    ws.cell(TITLE_ROW, 1, page.title or None).font = s["title"]
    ws.cell(TITLE_ROW, 1).alignment = s["left"]
    if page.subtitle:
        ws.cell(SUBTITLE_ROW, 1, page.subtitle).font = s["font"]
        ws.cell(SUBTITLE_ROW, 1).alignment = s["left"]


def _width(chars: int) -> float:
    """Column width for its longest entry (same rule as the CP pages)."""
    return (chars + 2) * 1.2


def _check_format(notes: Optional[List[dict]], page: RatePage, whose: str, values: List[object],
                  number_format: str, input_tab: str, source: str = "the ratebook") -> None:
    """Warn when a number format would print values differently from what they are: fewer decimals
    (0.975 as 0.98), or a % format on a value that is already a percent (-50 as -5000%)."""
    rounded = [v for v in values if _rounds(v, number_format)]
    if rounded:
        note(notes, "warning", f"{page.tab}: {whose} number format ({number_format}) rounds "
                               f"{', '.join(str(v) for v in rounded[:8])}{' and more' if len(rounded) > 8 else ''} "
                               f"from {source}. To print every decimal, add decimals to its NumberFormat on the "
                               f"Input File's '{input_tab}' tab.")
    blown_up = [v for v in values if _percent_of_percent(v, number_format)]
    if blown_up:
        v = blown_up[0]
        note(notes, "warning", f"{page.tab}: {whose} number format ({number_format}) multiplies by 100, so {v} "
                               f"prints as {_shown(v, number_format)}. If {source} holds whole percents (-50 for "
                               f"-50%), use the NumberFormat 0\"%\" on the Input File's '{input_tab}' tab instead: "
                               "it adds the % sign without multiplying.")


def page_setup(ws, page: RatePage, info: RatebookInfo, cfg: FCPConfig) -> None:
    """Print settings, header and footer: the same as the CP pages, values from the Input File. A class
    page is printed as filed: on one page, centred across it, usually with its own footer text."""
    f, hf = cfg.formatting, dict(cfg.header_footer)
    if page.footer_center:
        hf["FooterCenterTemplate"] = page.footer_center
    values = {"state": info.state, "state_abb": info.state_abb,
              "effective": info.effective.strftime(cfg.date_format)}

    # Repeat the title (and a table's headings) on every printed page; a list page has no headings.
    ws.print_title_rows = "1:" + str(class_heading_rows(page)[1] if page.grid else
                                     heading_row(page) - 1 if page.is_list else heading_row(page))
    # A long title must not be cut off in the PDF: the print area reaches as far right as it does.
    if page.grid:
        ws.print_area = f"A1:{get_column_letter(_class_page_last_column(ws, page))}{ws.max_row}"
    else:
        ws.print_area = f"A1:{get_column_letter(ws.max_column)}{ws.max_row + 1}"
        _widen_print_area_for_titles(ws)
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1                           # all columns on the page width ...
    ws.page_setup.fitToHeight = 1 if page.grid else 0      # ... and as many pages tall as needed (class page: one)
    ws.page_setup.firstPageNumber = 1                      # page numbers restart on every sheet
    ws.page_setup.useFirstPageNumber = True
    ws.print_options.horizontalCentered = bool(page.grid)  # flush left, like the other LOBs (class page: centred)
    ws.print_options.verticalCentered = False

    footers = [_hf_text(hf[k], values) for k in ("FooterLeftTemplate", "FooterCenterTemplate", "FooterRightTemplate")]
    lines = max((len(t.split("\n")) for t in footers if t.strip()), default=1)     # empty lines take room too
    m = ws.page_margins
    m.left, m.right, m.top = f["LeftMargin"], f["RightMargin"], f["TopMargin"]
    m.header, m.footer = f["HeaderMargin"], f["FooterMargin"]
    m.bottom = max(f["BottomMargin"], round(f["FooterMargin"] + lines * _FOOTER_LINE_INCHES + 0.05, 2))

    head_font, foot_font = f"{f['HeaderFontName']},Bold", f"{f['FooterFontName']},Bold"
    for part, key in ((ws.oddHeader.left, "HeaderLeftText"), (ws.oddHeader.center, "HeaderCenterTemplate"),
                      (ws.oddHeader.right, "HeaderRightTemplate")):
        _set_hf(part, _hf_text(hf[key], values), head_font, f["HeaderFontSize"])
    for part, text in zip((ws.oddFooter.left, ws.oddFooter.center, ws.oddFooter.right), footers):
        _set_hf(part, text, foot_font, f["FooterFontSize"])


def _set_hf(part, text, font, size):
    if text.strip():
        part.text, part.font, part.size = text, font, size


# Placeholders a template may use, and the Excel header/footer codes they become.
_HF_CODES = {"{tab}": "&A", "{page}": "&P", "{pages}": "&N"}
_HF_ALIASES = {"&[Tab]": "{tab}", "&[Page]": "{page}", "&[Pages]": "{pages}", "&P": "{page}", "&N": "{pages}"}


def _hf_text(template: str, values: Dict[str, str]) -> str:
    """Fill a header/footer template. {state}, {state_abb}, {effective} become text; {tab}, {page},
    {pages} become Excel's codes. Any other '&' is printed as an ampersand (Excel needs '&&' for one)."""
    text = template or ""
    for alias, placeholder in _HF_ALIASES.items():        # the Excel codes people may type
        text = text.replace(alias, placeholder)
    text = text.replace("&", "&&")
    for name, value in values.items():
        text = text.replace("{" + name + "}", str(value).replace("&", "&&"))
    for placeholder, code in _HF_CODES.items():
        text = text.replace(placeholder, code)
    return text


_LITERAL = re.compile(r'"[^"]*"|\[[^\]]*\]|\\.|_.|\*.')     # quoted text, [colour], \x, _x, *x in a format


def _format_code(number_format: str) -> str:
    """The first section of a number format without its literal text: 0"%" -> 0 (a typed % sign
    is not a percent format), '#,##0.00 "pts"' -> #,##0.00."""
    return _LITERAL.sub("", number_format.split(";")[0])


def _is_number(value) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _shown(value, number_format: str) -> str:
    """Roughly how a value looks in Excel with this number format (for column widths and messages)."""
    if not _is_number(value) or number_format in ("General", "@"):
        return "" if value is None else str(value)
    fmt = number_format.split(";")[0]
    code = _format_code(number_format)
    m = re.search(r"\.([0#?]+)", code)
    percent = code.count("%")
    text = f"{value * 100 ** percent:{',' if ',' in code else ''}.{len(m.group(1)) if m else 0}f}"
    literal = "".join(re.findall(r'"([^"]*)"', fmt)) + "".join(re.findall(r"\\(.)", fmt))
    return ("$" if "$" in code else "") + text + "%" * percent + literal


def _rounds(value, number_format: str) -> bool:
    """True when the number format prints value with fewer decimals than it has (0.975 as 0.98)."""
    if not _is_number(value) or number_format in ("General", "@"):
        return False
    fmt = _format_code(number_format)
    if "E" in fmt.upper():
        return False
    m = re.search(r"\.([0#?]+)", fmt)
    places = (len(m.group(1)) if m else 0) + 2 * fmt.count("%")
    return abs(value - round(value, places)) > 1e-9 * max(1.0, abs(value))


def _percent_of_percent(value, number_format: str) -> bool:
    """True when a % format (which multiplies by 100) meets a value that already looks like a
    percent: -50 meant as -50% prints as -5000%. A true fraction (0.25 for 25%) is at most 1."""
    return _is_number(value) and "%" in _format_code(number_format) and abs(value) > 1


def _fill_index(wb: Workbook, cfg: FCPConfig) -> None:
    """One link per page on the Index sheet, its title in capitals (as the CP Index)."""
    blue = Font(name=cfg.formatting["FontName"], size=cfg.formatting["FontSize"], color="0000FF")
    index = wb["Index"]
    for row, ws in enumerate(wb.worksheets[1:], start=1):
        cell = index.cell(row, 1, (ws["A1"].value or ws.title).upper())
        cell.hyperlink = f"#'{ws.title}'!A1"
        cell.font = blue
    index.column_dimensions["A"].width = max([len(str(c.value)) for c in index["A"] if c.value] + [10]) + 4


def file_date(info: RatebookInfo) -> str:
    """Effective date for file names (always MM-DD-YYYY, whatever the header shows)."""
    return info.effective.strftime(DATE_FMT)
