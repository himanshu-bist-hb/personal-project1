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
#     row 4   column headings          bold (italic if HeadingItalic), boxed, centred;
#                                      italic only on a page with HeadingStyle Italic
#     row 5+  the table                boxed, centred, flush left on the page
# with the same header, footer, fonts and margins (all set in the Input File).
#
# A table page may have more than one table: a column that names its own ratebook
# sheet ('Page Columns', RatebookSheet) goes in a further table below, and a table
# of one column is stretched across the first one's width (the LCM box under the
# Crime Endorsement deductibles). Columns may share a caption (GroupHeading), and
# a sheet name ending in * means the one ratebook sheet that starts that way.
#
# A column may put the rows in its own order (RowOrder): a ratebook sorts text such as
# "100%" before "50%". Whole rows move, so a factor always stays with its own label.
#
# A column may print a stand-in (IfBlank, e.g. 9,999,999) where the ratebook cell
# is blank, and a table's columns may all be made equally wide, or given a
# narrowest width (ColumnWidths).
#
# A page may also pick rows by a column it does not print (WhereColumn /
# WhereValue on 'Rate Pages'): the Basic and Broad cause of loss factor pages are
# one row each of the same ratebook sheet.
#
# A page may show only some of its ratebook table's rows (ShowOnly on the Input
# File's 'Page Columns' tab). What was left out, and any value the number format
# would round, is reported back as a note so nothing is dropped silently.
#
# A list page (the Input File's 'Page Rows' tab, e.g. IRPM) has no column
# headings: its lines are "label | value", two boxed, centred cells, starting
# where the headings would be. Each value comes from its own ratebook sheet
# (the one value under its column, or the row WhereColumn / WhereValue pick) or
# is typed on the Input File; a typed value is reported in the notes on every
# run, so it is not forgotten when it changes. A Plain list page (ListStyle on
# 'Rate Pages', e.g. RULE 8. MINIMUM PREMIUM) is laid out like a filed rule page:
# title, sub-title and "Label:  value" lines with no blank rows and no boxes.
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
from fnmatch import fnmatchcase
from datetime import date
from typing import Callable, Dict, Iterable, List, Optional, Tuple

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.styles.borders import Border, Side
from openpyxl.worksheet.pagebreak import Break
from openpyxl.utils import get_column_letter

from config.constants import (DATE_FMT, DETAIL_DATE_COL, DETAIL_DATE_ROW, DETAIL_SHEET,
                              DETAIL_STATE_COL, DETAIL_STATE_ROW, STATE_ABBREVIATIONS)
from CP.CPRates import _text_px, _widen_print_area_for_titles      # same text measuring / print-area rule as CP
from .fcp_config import (ROW_ORDER_NUMBERS, TEXT_COLUMN, BLANK_COLUMN, EVERY_ROW, PageBlock, ClassGrid, FCPConfig, PageColumn, PageRow, RateColumn,
                         RatePage, value_key, whole_number)

logger = logging.getLogger(__name__)

TITLE_ROW, SUBTITLE_ROW = 1, 3                      # row 2 is the blank spacer
_HEADER_SEARCH_ROWS = 40                            # how far down a ratebook sheet to look for the headings
_FOOTER_LINE_INCHES = 0.14                          # one 8pt footer line, with leading (as CP)
_PAPER_INCHES = (8.5, 11.0)                         # portrait letter
_TABLE_GAP = 3                                      # blank rows between two tables on a page, as filed
_SMALLEST_PRINT = 0.5                               # below this print scale a one-page table is hard to read


def subtitle_row(page: RatePage) -> int:
    """Row of the sub-title: under the blank spacer row, or right under the title on a Plain page."""
    return TITLE_ROW + 1 if page.plain or page.together else SUBTITLE_ROW


def subtitle_lines(page: RatePage) -> List[str]:
    """The sub-title's rows: usually one; a Subtitle typed on several lines (Alt+Enter) is one row per
    line, an empty line leaving a blank row (the text above the Milk Contamination table)."""
    return page.subtitle.split("\n") if page.subtitle else []


def heading_row(page: RatePage) -> int:
    """Row of the column headings (a list page's first line, as it has no headings): under the
    sub-title, or in its place when the page has none (so the table is always one blank row
    below the text above it). A Plain page has no blank rows: its lines follow the text above."""
    if page.plain:
        return TITLE_ROW + 1 + len(subtitle_lines(page))
    return SUBTITLE_ROW + len(subtitle_lines(page))


def table_heading_row(page: RatePage) -> int:
    """Row of the first table's column headings: one lower when its columns have a caption."""
    captioned = bool(page.tables) and any(c.group_heading for c in page.tables[0][1])
    return heading_row(page) + captioned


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
    names = list(getattr(ratebook, "sheet_names", ratebook))
    return [(p.tab, sheet) for p in pages for sheet in p.sheets if not _matching(names, sheet)]


def _matching(names: Iterable[str], sheet: str) -> List[str]:
    """The ratebook sheets an Input File sheet name means: that one, or with a trailing * every one
    that starts that way (for a long name that Excel cuts off at 31 characters). A space at either
    end of a ratebook tab name is ignored: a name cut off just after a word can end in one, which
    cannot be seen on the tab or typed on the Input File."""
    if sheet.endswith("*"):
        return [n for n in names if n.startswith(sheet[:-1])]
    return [sheet] if sheet in names else [n for n in names if n.strip() == sheet]


class RatebookHierarchy:
    """The NWAG ratebook first, then the Countrywide (CW) one: a table is read from NWAG when NWAG
    has it, and from CW only when it does not.

    A table is found by its tab name. Excel cuts a long name at 31 characters and numbers the
    duplicates "(1)", "(2)", so the same table can have another tab name in the other ratebook (or
    the same tab name can be another table). The full table name in each sheet's "Code" row settles
    it: before taking a table from CW, NWAG is searched for that Code under a similar tab name."""

    def __init__(self, nwag: pd.ExcelFile, cw: pd.ExcelFile):
        self.nwag, self.cw = nwag, cw
        self.sheet_names = list(dict.fromkeys([*nwag.sheet_names, *cw.sheet_names]))
        self.from_cw: Dict[str, list] = {}       # CW tab name -> the pages that used it
        self.warnings: Dict[str, None] = {}      # in the order they came up, once each
        self._codes: Dict[Tuple[int, str], str] = {}

    def find(self, sheet: str, page: RatePage) -> Tuple[pd.ExcelFile, List[str]]:
        """(the ratebook to read, the tabs in it that sheet means)."""
        mine, theirs = _matching(self.nwag.sheet_names, sheet), _matching(self.cw.sheet_names, sheet)
        if mine:
            if len(mine) == 1 and len(theirs) == 1:
                ours, other = self._code(self.nwag, mine[0]), self._code(self.cw, theirs[0])
                if ours and other and ours != other:
                    self.warnings[f"{page.tab}: the tab '{mine[0]}' is a different table in the two ratebooks "
                                  f"(NWAG Code {ours}, CW Code {other}). NWAG's was used. Check that it is the "
                                  "one this page should print."] = None
            return self.nwag, mine
        if len(theirs) == 1:
            code = self._code(self.cw, theirs[0])
            stem = _tab_stem(theirs[0])
            same = [n for n in self.nwag.sheet_names
                    if code and _tab_stem(n) == stem and self._code(self.nwag, n) == code]
            if same:
                return self.nwag, same
        if theirs:
            for name in theirs:
                pages = self.from_cw.setdefault(name, [])
                if page.tab not in pages:
                    pages.append(page.tab)
        return (self.cw, theirs) if theirs else (self.nwag, [])

    def _code(self, book: pd.ExcelFile, name: str) -> str:
        """The full table name a ratebook sheet gives beside "Code" ("" if it has none)."""
        key = (id(book), name)
        if key not in self._codes:
            top = pd.read_excel(book, sheet_name=name, header=None, dtype=object, nrows=12)
            self._codes[key] = ""
            for row in top.itertuples(index=False, name=None):
                cells = [_clean(v) for v in row]
                if cells and cells[0] == "Code":
                    self._codes[key] = next((str(v) for v in cells[1:] if v is not None), "")
                    break
        return self._codes[key]

    def report(self) -> List[dict]:
        """What to tell the person after a build: the tables that came from CW, and any doubt."""
        out = [{"level": "warning", "text": text} for text in self.warnings]
        if self.from_cw:
            used = "; ".join(f"{', '.join(pages)} ('{name}')" for name, pages in self.from_cw.items())
            out.append({"level": "info", "text": "Read from the Countrywide ratebook, because the NWAG ratebook "
                                                 f"does not have the table: {used}."})
        else:
            out.append({"level": "info", "text": "Every table was in the NWAG ratebook; nothing was read from "
                                                 "the Countrywide ratebook."})
        return out


def _tab_stem(name: str) -> str:
    """A tab name without its "(1)" and cut short, to compare names Excel truncated differently."""
    return re.sub(r" \(\d+\)$", "", name.strip())[:26].casefold()


def _read_sheet(ratebook: pd.ExcelFile, sheet: str, page: RatePage) -> pd.DataFrame:
    """A ratebook sheet as it is, without headers. ratebook: one ratebook, or a RatebookHierarchy."""
    if isinstance(ratebook, RatebookHierarchy):
        ratebook, found = ratebook.find(sheet, page)
    else:
        found = _matching(ratebook.sheet_names, sheet)
    if len(found) > 1:
        raise ValueError(f"'{sheet}' (for the {page.tab} page) matches {len(found)} ratebook sheets: "
                         f"{_some(found, 6)}. Write the one to read, in full, on the FCP Input File.")
    return pd.read_excel(ratebook, sheet_name=found[0] if found else sheet, header=None, dtype=object)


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


def read_tables(ratebook: pd.ExcelFile, page: RatePage,
                notes: Optional[List[dict]] = None) -> List[Tuple[Tuple[PageColumn, ...], pd.DataFrame]]:
    """The page's tables (see RatePage.tables): (columns, their values headed with the rate-page headings)."""
    tables = []
    for sheet, cols in page.tables:
        by_row = tuple(c for c in cols if c.match_column != EVERY_ROW)
        table = _read_table(ratebook, page, sheet, by_row, notes)
        for k, col in enumerate(cols):               # one value from its own sheet, beside every row
            if col.match_column == EVERY_ROW:
                row = PageRow(label=col.heading, ratebook_sheet=col.sheet, ratebook_column=col.ratebook_column,
                              value=None, number_format=col.number_format)
                table.insert(k, col.heading, [_read_one_value(ratebook, page, row, {}, notes, "Page Columns")]
                             * len(table), allow_duplicates=True)
        tables.append((cols, table))
    for (sheet, _), (cols, table) in zip(page.tables[1:], tables[1:]):
        if len(cols) == 1 and len(table) > 1:      # a lone box such as the LCM is expected to hold one value
            note(notes, "warning", f"{page.tab}: the '{sheet}' sheet has {len(table)} values for "
                                   f"{_one_line(cols[0].heading)}, and all are printed. Check the ratebook.")
    return tables


def _read_table(ratebook: pd.ExcelFile, page: RatePage, sheet: str, columns: Tuple[PageColumn, ...],
                notes: Optional[List[dict]]) -> pd.DataFrame:
    """One table's columns from its ratebook sheet, headed with the rate-page headings.

    The heading row is found by name (the row that has every RatebookColumn), so it does not
    matter how many description rows the ratebook has above the table. A column with a ShowOnly
    keeps only the rows it lists; what it leaves out goes into notes."""
    where = f"the '{sheet}' sheet (for the {page.tab} page)"
    raw = _read_sheet(ratebook, sheet, page)
    wanted = [c.ratebook_column for c in columns]
    pick = page.where_column if sheet == page.ratebook_sheet else ""   # WhereColumn is for the page's own sheet
    tops = [c.range_to for c in columns if c.range_to]    # read too: the upper ends of the range columns
    if any(c.where_column for c in columns):
        cells = _cross_table(raw, page, columns, sheet, where, notes)
    else:
        i, positions = _find_columns(raw, wanted + tops + ([pick] if pick else []), where,
                                     "Rate Pages" if pick else "Page Columns")
        cells = [[_clean(v) for v in r] for r in raw.iloc[i + 1:, positions].itertuples(index=False, name=None)]
    if tops:
        _join_ranges(cells, page, columns, sheet, notes)
    found = [([_as_number(v, col.number_format) for v, col in zip(r, columns)],
              r[-1] if pick else None)
             for r in cells]
    found = [(r, key) for r, key in found if any(v is not None for v in r)]
    if not found:
        raise ValueError(f"There are no values under the column(s) {', '.join(wanted)} in {where}.")
    rows = _picked_rows(found, page, where, notes) if pick else [r for r, _ in found]
    if pick and len(columns) == 1 and len(rows) > 1:       # a lone box such as a factor is expected to hold one value
        note(notes, "warning", f"{page.tab}: {len(rows)} rows of the '{sheet}' sheet have {pick} = "
                               f"{_typed(page.where_value)}, and all are printed. Check the ratebook.")
    rows = _show_only(rows, page, columns, sheet, where, notes)
    _fill_blanks(rows, page, columns, notes)
    _order_rows(rows, page, columns, sheet, notes)
    rows = _and_higher(rows, page, columns, sheet, notes)
    _print_as(rows, page, columns, sheet, notes)          # last: the rules above see the ratebook's values
    return pd.DataFrame(rows, columns=[c.heading for c in columns], dtype=object)


def _cross_table(raw: pd.DataFrame, page: RatePage, columns, sheet: str, where: str,
                 notes: Optional[List[dict]]) -> list:
    """The rows of a cross table: one for each combination of the columns without a WhereColumn (the
    Inside and Outside limits), in the order the ratebook first has it. Each column with a WhereColumn
    takes its value from that combination's row where WhereColumn is WhereValue (the Office factor).
    A combination a column has no single value for stops the build rather than print a blank or a guess."""
    keys = [k for k, c in enumerate(columns) if not c.where_column]
    crossed = [k for k, c in enumerate(columns) if c.where_column]
    wanted = [c.ratebook_column for c in columns] + [columns[k].where_column for k in crossed]
    i, positions = _find_columns(raw, wanted, where, "Page Columns")
    rows: Dict[tuple, list] = {}
    matched: Dict[int, Dict[str, str]] = {k: {} for k in crossed}    # column -> the ratebook values it took
    unused: Dict[str, str] = {}
    for data in raw.iloc[i + 1:, positions].itertuples(index=False, name=None):
        cells = [_clean(v) for v in data]
        key_values = [_as_number(cells[k], columns[k].number_format) for k in keys]
        if all(v is None for v in key_values):
            continue
        key = tuple(value_key(v) for v in key_values)
        for n, k in enumerate(crossed):
            picked = cells[len(columns) + n]
            if picked is None or not fnmatchcase(value_key(picked), value_key(columns[k].where_value)):
                if picked is not None:
                    unused.setdefault(value_key(picked), _typed(picked))
                continue
            matched[k][value_key(picked)] = _typed(picked)
            row = rows.get(key)
            if row is None:
                row = rows[key] = [None] * len(columns)
                for at, v in zip(keys, key_values):
                    row[at] = v
            value = _as_number(cells[k], columns[k].number_format)
            if row[k] is not None and value != row[k]:
                raise ValueError(f"{where[0].upper()}{where[1:]} has different values for "
                                 f"{columns[k].where_column} {_typed(picked)} at {', '.join(_typed(v) for v in key_values)} "
                                 f"({_typed(row[k])}, {_typed(value)}). Check the ratebook.")
            row[k] = value
    taken = {key for found in matched.values() for key in found}
    for k in crossed:
        col = columns[k]
        if len(matched[k]) != 1:
            has = ", ".join(dict.fromkeys([*(v for m in matched.values() for v in m.values()), *unused.values()]))
            what = "no" if not matched[k] else f"more than one ({', '.join(matched[k].values())})"
            raise ValueError(f"{where[0].upper()}{where[1:]} has {what} {col.where_column} like '{col.where_value}' for "
                             f"the {_one_line(col.heading)} column. It has: {has}. Set that column's WhereValue on the "
                             "FCP Input File's 'Page Columns' tab to one of these.")
    for k in crossed:
        gaps = [", ".join(_typed(row[at]) for at in keys) for row in rows.values() if row[k] is None]
        if gaps:
            raise ValueError(f"{where[0].upper()}{where[1:]} has no {_one_line(columns[k].heading)} value at "
                             f"{'; '.join(gaps[:5])}{' and more' if len(gaps) > 5 else ''} "
                             f"({', '.join(_one_line(columns[at].heading) for at in keys)}). Check the ratebook.")
    left = [name for key, name in unused.items() if key not in taken]
    if left:
        note(notes, "warning", f"{page.tab}: the '{sheet}' sheet also has {columns[crossed[0]].where_column} "
                               f"{_some(left)}, which has no column on the page, so it is not printed.")
    return list(rows.values())


def _join_ranges(cells, page: RatePage, columns, sheet: str, notes: Optional[List[dict]]) -> None:
    """Replace the bottom of each RangeTo column's range, in cells (the columns, then one top per
    range column), with the text the page prints: "5,000,000 and less" for the first range (from 0
    or blank), "5,000,001 - 10,000,000", and "75,000,001 and greater" where the top is blank. The
    commas are typed into the text, so they do not depend on the PC's regional setting; a
    NumberFormat without a comma leaves them out. A range that does not follow on from the one
    above it, or an open end above the last row, is printed as it is and warned about."""
    top_at = len(columns)
    for c, col in enumerate(columns):
        if not col.range_to:
            continue
        commas = "," in col.number_format or col.number_format == "General"

        def shown(n):
            n = int(n) if float(n).is_integer() else n
            return f"{n:,}" if commas else str(n)

        previous, open_rows, gaps, last = None, [], [], None
        for k, row in enumerate(cells):
            if row[c] is None and row[top_at] is None:
                continue                                  # an empty line of the sheet
            low, high = (None if v is None else _number_in(v) for v in (row[c], row[top_at]))
            if (low is None and row[c] is not None) or (high is None and row[top_at] is not None) or (
                    not low and high is None):
                raise ValueError(f"The '{sheet}' sheet (for the {page.tab} page) has a range that cannot be read: "
                                 f"{col.ratebook_column} {row[c]!r}, {col.range_to} {row[top_at]!r}.")
            if col.range_dash and low is not None and high is not None:
                text = f"{shown(low)}-{shown(high)}"
            elif not low:                                 # from 0, or from nothing
                text = f"{shown(high)} and less"
            elif high is None:
                text = f"{shown(low)} and greater"
                open_rows.append(k)
            else:
                text = f"{shown(low)} - {shown(high)}"
            if previous is not None and low != previous + 1:
                gaps.append(text)
            previous, last, row[c] = high, k, text
        if gaps or any(k != last for k in open_rows):
            what = f"the range(s) {', '.join(gaps[:4])} do not follow on from the one above" if gaps else (
                "a range above the last one has no upper end")
            note(notes, "warning", f"{page.tab}: in the '{sheet}' sheet, {what}. They are printed as the "
                                   "ratebook has them; check it.")
        top_at += 1


def _picked_rows(found, page: RatePage, where: str, notes: Optional[List[dict]]) -> list:
    """The rows whose WhereColumn holds the page's WhereValue ('Rate Pages' tab); found is
    [(printed values, that column's value)]. No such row stops the build: the page would be empty."""
    wanted = value_key(page.where_value)
    rows = [r for r, key in found if key is not None and value_key(key) == wanted]
    if not rows:
        have = _some(dict.fromkeys(_typed(key) for _, key in found if key is not None), 8) or "nothing"
        raise ValueError(f"No row of {where} has {page.where_column} = {_typed(page.where_value)} (it has: {have}). "
                         "Check the WhereColumn / WhereValue on the FCP Input File's 'Rate Pages' tab.")
    if len(found) > len(rows):
        note(notes, "info", f"{page.tab}: shows only the row(s) where {page.where_column} is "
                            f"{_typed(page.where_value)}; {len(found) - len(rows)} other row(s) of the sheet are not "
                            "printed (WhereColumn / WhereValue on the Input File's 'Rate Pages' tab).")
    return rows


def _show_only(rows, page: RatePage, columns, sheet: str, where: str, notes: Optional[List[dict]]):
    """The rows every ShowOnly of the page keeps. Says which values were left out, and which
    listed values the ratebook does not have (a code missing from the rate page must be seen)."""
    for c, col in enumerate(columns):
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
                                   f"but the ratebook's '{sheet}' sheet has no such row.")
        rows = kept
    return rows


def _fill_blanks(rows, page: RatePage, columns, notes: Optional[List[dict]]) -> None:
    """Print a column's IfBlank where its ratebook cell is blank (the open-ended last range has no
    Maximum in the ratebook; the filed page prints 9,999,999). It is a typed value, so every run
    says where it went; a blank above the last row may be a gap in the ratebook, so that warns."""
    for c, col in enumerate(columns):
        if col.if_blank is None:
            continue
        blank = [i for i, r in enumerate(rows) if r[c] is None]
        if not blank:
            continue
        value = _as_number(_clean(col.if_blank), col.number_format)
        for i in blank:
            rows[i][c] = value
        where_to = "the last row" if blank == [len(rows) - 1] else f"table row(s) {_some(i + 1 for i in blank)}"
        gap = blank != [len(rows) - 1]
        note(notes, "warning" if gap else "info",
             f"{page.tab}: the ratebook has no {_one_line(col.heading)} in {where_to}, so "
             f"{_shown(value, col.number_format)} is printed there (IfBlank on the Input File's 'Page Columns' tab)."
             + (" Only the last row is expected to be blank: check the ratebook." if gap else ""))


_NUMBER_TEXT = re.compile(r"(-?(?:\d[\d,]*)(?:\.\d+)?)\s*(%?)")     # "50%", "1,000", "0.5"


def _number_in(v) -> Optional[float]:
    """The number a value stands for, for sorting: 50 for 50, 0.5 for the text "50%". None for words."""
    if _is_number(v):
        return v
    m = _NUMBER_TEXT.fullmatch(v) if isinstance(v, str) else None
    return float(m.group(1).replace(",", "")) / (100 if m.group(2) else 1) if m else None


def _order_rows(rows, page: RatePage, columns, sheet: str, notes: Optional[List[dict]]) -> None:
    """Put a table's rows in a column's RowOrder (a ratebook lists text such as "100%" before "50%").
    Whole rows move, so every value stays with the others of its ratebook row. A value the order does
    not mention is not dropped: it goes to the bottom, and is reported."""
    for c, col in reversed(list(enumerate(columns))):       # the leftmost RowOrder has the last word
        if not col.row_order:
            continue
        places = {value_key(entry): i for i, entry in enumerate(col.row_order)}
        numbers = places.get(ROW_ORDER_NUMBERS)

        def place(row):
            v = row[c]
            if v is not None and value_key(v) in places:
                return places[value_key(v)], 0
            n = _number_in(v)
            if numbers is not None and n is not None:
                return numbers, n
            return len(places), 0

        rows.sort(key=place)                                # stable: ties keep the ratebook's order
        heading = _one_line(col.heading)
        unplaced = [r[c] for r in rows if place(r)[0] == len(places)]
        if unplaced:
            shown = _some("(blank)" if v is None else v for v in unplaced)
            note(notes, "warning", f"{page.tab}: {heading} {shown} is not in the RowOrder on the Input File's "
                                   "'Page Columns' tab, so it is printed at the bottom. Add it where it belongs.")
        have = {value_key(r[c]) for r in rows if r[c] is not None}
        absent = [e for e in col.row_order if value_key(e) != ROW_ORDER_NUMBERS and value_key(e) not in have]
        if absent:
            note(notes, "warning", f"{page.tab}: the Input File's RowOrder lists {heading} {', '.join(absent)}, "
                                   f"but the ratebook's '{sheet}' sheet has no such row.")


def _and_higher(rows, page: RatePage, columns, sheet: str, notes: Optional[List[dict]]) -> list:
    """A column with AndHigher (the deductible): the last rows that have the same values in every other
    column become one row, "10000 and higher", from the first of them. Which row that is comes from the
    ratebook, so a rate that changes higher up gets its own row. The column must rise down the table."""
    for c, col in enumerate(columns):
        if not col.and_higher or len(columns) < 2 or not rows:
            continue
        numbers = [_number_in(r[c]) for r in rows]
        if any(n is None for n in numbers) or any(a >= b for a, b in zip(numbers, numbers[1:])):
            raise ValueError(f"The '{sheet}' sheet (for the {page.tab} page) does not list {col.ratebook_column} as "
                             f"numbers from smallest to largest, so its last rows cannot be printed as "
                             f"\"{col.and_higher}\". Check the ratebook, or give that column a RowOrder of  numbers  "
                             "on the FCP Input File's 'Page Columns' tab.")
        rest = [tuple(v for k, v in enumerate(r) if k != c) for r in rows]
        start = len(rows) - 1
        while start and rest[start - 1] == rest[-1]:
            start -= 1
        if start == len(rows) - 1:
            note(notes, "warning", f"{page.tab}: the last {col.ratebook_column} ({_typed(rows[-1][c])}) has its own "
                                   f"values, so it is not printed as \"{col.and_higher}\". Check the ratebook.")
            continue
        merged = [_typed(r[c]) for r in rows[start + 1:]]
        rows = rows[:start + 1]
        first = _typed(rows[start][c])
        rows[start] = [f"{first} {col.and_higher}" if k == c else v for k, v in enumerate(rows[start])]
        note(notes, "info", f"{page.tab}: {col.ratebook_column} {_some(merged)} have the same values as {first}, so "
                            f"they are printed as one row, \"{first} {col.and_higher}\".")
    return rows


def _print_as(rows, page: RatePage, columns, sheet: str, notes: Optional[List[dict]]) -> None:
    """A column with a PrintAs prints what is typed beside its ratebook value instead of the value
    (the aggregate limit that goes with each occurrence limit, which the ratebook does not have). A
    value with nothing typed for it stops the build rather than print a guess; the typed pairs are
    reported on every run, so they are never carried into a new filing unnoticed."""
    for c, col in enumerate(columns):
        if not col.print_as:
            continue
        typed = {value_key(value): printed for value, printed in col.print_as}
        starts = [key for key in typed if key.endswith("*")]

        def entry(v):
            """The PrintAs entry (as compared) for a ratebook value: its own, else one ending in * that it starts with."""
            key = value_key(v)
            return key if key in typed else next((s for s in starts if key.startswith(s[:-1])), None)

        heading = _one_line(col.heading)
        found = [r[c] for r in rows]
        unknown = [v for v in found if v is None or entry(v) is None]
        if unknown:
            raise ValueError(f"The {page.tab} page has no {heading} for {col.ratebook_column} "
                             f"{_some('(blank)' if v is None else _typed(v) for v in unknown)} (from the '{sheet}' "
                             "sheet). Add it to that column's PrintAs on the FCP Input File's 'Page Columns' tab.")
        for r in rows:
            r[c] = _as_number(typed[entry(r[c])], col.number_format)
        have = {entry(v) for v in found}
        unused = [value for value, _ in col.print_as if value_key(value) not in have]
        if unused:
            note(notes, "warning", f"{page.tab}: the {heading} PrintAs lists {col.ratebook_column} "
                                   f"{', '.join(unused)}, but the ratebook's '{sheet}' sheet has no such row.")
        used = ", ".join(dict.fromkeys(f"{_typed(v)} = {_shown(r[c], col.number_format)}" for v, r in zip(found, rows)))
        note(notes, "info", f"{page.tab}: {heading} is typed on the Input File's 'Page Columns' tab (PrintAs), not "
                            f"read from the ratebook ({col.ratebook_column} = {heading}: {used}). "
                            "Check it is still right.")


def _find_columns(raw: pd.DataFrame, wanted: List[str], where: str, input_tab: str) -> Tuple[int, List[int]]:
    """(heading row, position of each wanted column) in a ratebook sheet read without headers.
    The heading row is the first one that has every wanted name, so the description rows above
    a ratebook table ('Code', 'Policy Line', ...) do not matter."""
    for i in range(min(len(raw), _HEADER_SEARCH_ROWS)):
        names = [str(_clean(v) or "") for v in raw.iloc[i]]
        if all(w in names for w in wanted):
            return i, [names.index(w) for w in wanted]
    entries = {"Class Page Layout": "RatebookName", "Page Rows": "RatebookColumn / WhereColumn",
               "Rate Pages": "WhereColumn (and 'Page Columns' RatebookColumn)"}.get(input_tab,
                                                                                                    "RatebookColumn")
    raise ValueError(f"Could not find the column(s) {', '.join(wanted)} in {where}. "
                     f"Check the {entries} entries on the FCP Input File's '{input_tab}' tab.")


def read_list(ratebook: pd.ExcelFile, page: RatePage,
              notes: Optional[List[dict]] = None) -> List[Tuple[PageRow, object]]:
    """A list page's lines: (its Input File row, the value to print). A typed value is reported in
    notes on every run, so a value that is not in the ratebook is never updated by accident."""
    sheets: Dict[str, pd.DataFrame] = {}            # a sheet two lines share is read once
    lines = []
    typed = sum(row.typed for row in page.rows)
    if page.wording and typed:                      # a page of typed wording says so once, not line by line
        note(notes, "info", f"{page.tab}: {typed} line(s) are typed on the Input File's 'Page Rows' tab (not read "
                            "from the ratebook). Check they are still right.")
    for row in page.rows:
        if row.typed:
            value = _as_number(_clean(row.value), row.number_format)
            if not page.wording:
                note(notes, "info", f"{page.tab}: {row.label} is {_shown(value, row.number_format)}, typed on the "
                                    "Input File's 'Page Rows' tab (not read from the ratebook). Check it is still right.")
        else:
            value = _read_one_value(ratebook, page, row, sheets, notes)
        lines.append((row, value))
    return lines


def _read_one_value(ratebook: pd.ExcelFile, page: RatePage, row: PageRow, sheets: Dict[str, pd.DataFrame],
                    notes: Optional[List[dict]] = None, input_tab: str = "Page Rows"):
    """The value under row.ratebook_column in its ratebook sheet. Such a sheet holds one value
    (IRPMMaximumCredit: Constant Y, MaximumCredit -50), or one per row, and then WhereColumn /
    WhereValue pick the row (PolicyMinimumPremium_Ext: PERP Indicator FALSE 1000, TRUE 2500); the
    other rows' values are reported in notes. Different values left to choose from could print
    the wrong one, so they stop the build instead of guessing."""
    label = _one_line(row.label).rstrip(":")
    where = f"the '{row.ratebook_sheet}' sheet (for {label} on the {page.tab} page)"
    if row.ratebook_sheet not in sheets:
        sheets[row.ratebook_sheet] = _read_sheet(ratebook, row.ratebook_sheet, page)
    raw = sheets[row.ratebook_sheet]
    wanted = [row.ratebook_column] + ([row.where_column] if row.where_column else [])
    i, positions = _find_columns(raw, wanted, where, input_tab)
    pairs = [(_as_number(_clean(v), row.number_format), _clean(k) if row.where_column else None)
             for v, k in zip(raw.iloc[i + 1:, positions[0]], raw.iloc[i + 1:, positions[-1]])]
    pairs = [(v, k) for v, k in pairs if v is not None]
    if not pairs:
        raise ValueError(f"There is no value under {row.ratebook_column} in {where}.")
    if row.where_column:
        wanted_key = value_key(row.where_value)
        picked = [v for v, k in pairs if k is not None and value_key(k) == wanted_key]
        if not picked:
            have = _some(dict.fromkeys(_typed(k) for _, k in pairs if k is not None), 8) or "nothing"
            raise ValueError(f"No row of {where} has {row.where_column} = {_typed(row.where_value)} (it has: {have}). "
                             "Check the WhereColumn / WhereValue on the FCP Input File's 'Page Rows' tab.")
        others = [f"{row.where_column} {_typed(k)}: {_shown(v, row.number_format)}"
                  for v, k in pairs if k is None or value_key(k) != wanted_key]
        if others:
            note(notes, "info", f"{page.tab}: {label} is the '{row.ratebook_sheet}' value where {row.where_column} is "
                                f"{_typed(row.where_value)}. Not printed: {_some(dict.fromkeys(others), 6)} (as set by "
                                "WhereColumn / WhereValue on the Input File's 'Page Rows' tab).")
    else:
        picked = [v for v, _ in pairs]
    distinct = list(dict.fromkeys(picked))
    if len(distinct) > 1:
        which = f" where {row.where_column} is {_typed(row.where_value)}" if row.where_column else ""
        fix = ("the WhereColumn / WhereValue" if row.where_column else
               "the RatebookSheet / RatebookColumn, or fill in WhereColumn / WhereValue to pick one row,")
        raise ValueError(f"{where[0].upper()}{where[1:]} has {len(distinct)} different values under "
                         f"{row.ratebook_column}{which} ({', '.join(str(v) for v in distinct[:6])}), but the page "
                         f"prints one. Check the ratebook, or {fix} on the FCP Input File's '{input_tab}' tab.")
    return distinct[0]


def read_blocks(ratebook: pd.ExcelFile, page: RatePage,
                notes: Optional[List[dict]] = None) -> List[Tuple[PageBlock, object]]:
    """A page of blocks: (block, what it prints): a value block's number, a table block's rows (those
    of its sheets one after another, with its Text in a "(text)" column), otherwise None."""
    sheets: Dict[str, pd.DataFrame] = {}
    out = []
    for block in page.blocks:
        content = None
        if block.kind == "value":
            content = _read_one_value(ratebook, page, block.row, sheets, notes, "Page Blocks")
        elif block.kind == "table":
            read = tuple(c for c in block.columns
                         if c.ratebook_column not in (TEXT_COLUMN, BLANK_COLUMN) and not c.match_column)
            content = []
            for sheet, text in block.sources:
                said: List[dict] = []
                table = _read_table(ratebook, page, sheet, read, said)
                if notes is not None:            # sheets stacked in one table often say the same thing: once
                    notes.extend(n for n in said if n not in notes)
                for values in table.itertuples(index=False, name=None):
                    values = iter(values)
                    content.append([text if c.ratebook_column == TEXT_COLUMN
                                    else None if c.match_column or c.ratebook_column == BLANK_COLUMN
                                    else next(values) for c in block.columns])
            for k, col in enumerate(block.columns):
                if col.match_column:
                    _look_up(ratebook, page, col, k, content, sheets, notes)
        out.append((block, content))
    return out


def _look_up(ratebook: pd.ExcelFile, page: RatePage, col: PageColumn, k: int, rows: List[list],
             sheets: Dict[str, pd.DataFrame], notes: Optional[List[dict]]) -> None:
    """Fill column k of a block table from the column's own sheet: each row takes the value whose
    MatchColumn holds the row's first value (the Maximum of the Gold option). A row the sheet has no
    single value for stops the build rather than print a blank or a guess."""
    heading = _one_line(col.heading)
    where = f"the '{col.sheet}' sheet (for {heading} on the {page.tab} page)"
    if col.sheet not in sheets:
        sheets[col.sheet] = _read_sheet(ratebook, col.sheet, page)
    raw = sheets[col.sheet]
    i, (key_at, value_at) = _find_columns(raw, [col.match_column, col.ratebook_column], where, "Page Columns")
    found: Dict[str, list] = {}
    names: Dict[str, str] = {}
    for key, value in zip(raw.iloc[i + 1:, key_at], raw.iloc[i + 1:, value_at]):
        key, value = _clean(key), _as_number(_clean(value), col.number_format)
        if key is None or value is None:
            continue
        names[value_key(key)] = _typed(key)
        values = found.setdefault(value_key(key), [])
        if value not in values:
            values.append(value)
    used = set()
    for row in rows:
        values = found.get(value_key(row[0]), [])
        if len(values) != 1:
            has = "no" if not values else f"{len(values)} different"
            raise ValueError(f"{where[0].upper()}{where[1:]} has {has} {col.ratebook_column} for "
                             f"{col.match_column} {_typed(row[0])}. Check the ratebook, or that column's row on the "
                             "FCP Input File's 'Page Columns' tab.")
        row[k] = values[0]
        used.add(value_key(row[0]))
    unused = [names[key] for key in found if key not in used]
    if unused:
        note(notes, "warning", f"{page.tab}: the '{col.sheet}' sheet also has {col.match_column} {_some(unused)}, "
                               f"which the table does not list, so its {heading} is not printed. Check the ratebook.")


def _typed(v) -> str:
    """A ratebook or Input File value as Excel shows it in a message: FALSE (not False), 31 (not 31.0)."""
    if isinstance(v, bool):
        return str(v).upper()
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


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
    raw = _read_sheet(ratebook, page.ratebook_sheet, page)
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
            read, write = ((read_blocks, write_blocks_page) if page.blocks else
                           (read_class_rates, write_class_page) if page.grid else
                           (read_list, write_list_page) if page.is_list else (read_tables, write_page))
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


def write_page(ws, page: RatePage, tables: List[Tuple[Tuple[PageColumn, ...], pd.DataFrame]], cfg: FCPConfig,
               notes: Optional[List[dict]] = None) -> None:
    """Title, sub-title and the boxed table or tables (see the layout at the top of this file)."""
    s = _styles(cfg)
    _write_titles(ws, page, s)
    across = len(tables[0][0])                       # a one-column table below is stretched to this width
    widths = [0] * max(len(cols) for cols, _ in tables)
    captions, heights = [], {}                       # captions: (first column, last column, text)
    top = heading_row(page)
    for k, (columns, table) in enumerate(tables):
        span = across if k and len(columns) == 1 else 1
        if k:
            top = ws.max_row + 1 + _TABLE_GAP
        if any(col.group_heading for col in columns):
            c = 0
            while c < len(columns):
                text, end = columns[c].group_heading, c
                while text and end + 1 < len(columns) and columns[end + 1].group_heading == text:
                    end += 1
                if text:
                    last = end + 1 if span == 1 else span
                    _put_heading(ws, page, s, top, c + 1, last, text, upright=True)
                    captions.append((c + 1, last, text))
                c = end + 1
            top += 1
        for c, col in enumerate(columns, start=1):
            _put_heading(ws, page, s, top, c, span if span > 1 else c, col.heading, upright=span > 1)
            lines = col.heading.split("\n")          # Alt+Enter in a Heading breaks it onto a second line
            heights[top] = max(heights.get(top, 1), len(lines))
            longest = max(len(t) for t in lines)
            values = list(table.iloc[:, c - 1])
            for r, value in enumerate(values, start=top + 1):
                cell = ws.cell(r, c, value)
                cell.font, cell.border = s["font"], s["box"]
                cell.alignment = s["center"] if col.align == "center" else Alignment(horizontal=col.align,
                                                                                      vertical="center")
                cell.number_format = _in_thousands(value, col.number_format)
                if span > 1:
                    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=span)
                longest = max(longest, len(_shown(value, col.number_format)))
            if span == 1:
                widths[c - 1] = max(widths[c - 1], longest)
            _check_format(notes, page, f"the {col.heading} column's", values, col.number_format, "Page Columns")
    if page.equal_widths:
        widths = [max(widths)] * len(widths)
    for c, longest in enumerate(widths, start=1):          # same column-width rule as the CP pages
        ws.column_dimensions[get_column_letter(c)].width = max(_width(longest), page.min_width)
    for first, last, text in captions:                     # a caption wider than its columns widens the last one
        have = sum(ws.column_dimensions[get_column_letter(c)].width for c in range(first, last + 1))
        if _width(len(text)) > have:
            ws.column_dimensions[get_column_letter(last)].width += _width(len(text)) - have
    for row, lines in heights.items():                     # heading rows: padded, one line of height per line
        ws.row_dimensions[row].height = _heading_height(cfg, lines)


def _heading_height(cfg: FCPConfig, lines: int) -> float:
    """Row height for a heading of this many lines, with room between the bold text and its border."""
    return round(cfg.formatting["FontSize"] * 1.3 * lines + 4, 2)


def _put_heading(ws, page: RatePage, s: Dict[str, object], row: int, first: int, last: int, text: str,
                 upright: bool) -> None:
    """A column heading or caption across columns first..last, in the page's HeadingStyle. upright:
    it is over more than one column, which an Open page does not print in italics."""
    cell = ws.cell(row, first, text)
    cell.font, cell.border, cell.alignment = s["heading"], s["box"], s["center"]
    if page.heading_style != "bold":
        italic = page.heading_style == "italic" or (page.heading_style == "open" and not upright)
        cell.font = Font(name=s["font"].name, size=s["font"].size, italic=italic)
    if page.heading_style == "open":
        cell.border = Border()
    if "\n" in text:
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if last > first:
        ws.merge_cells(start_row=row, start_column=first, end_row=row, end_column=last)


def _in_thousands(value, number_format: str) -> str:
    """number_format, or for 100,000 and over in a whole-number comma format, one with the commas
    typed in. Excel groups #,##0 by the PC's regional setting (99,99,999 on an Indian one), and
    the filed pages group in thousands (9,999,999) whatever PC built them."""
    if number_format not in ("#,##0", "$#,##0") or not _is_number(value) or not 100_000 <= value < 1_000_000_000:
        return number_format
    return number_format[:-len("#,##0")] + ('0","000","000' if value >= 1_000_000 else '0","000')


def write_list_page(ws, page: RatePage, lines: List[Tuple[PageRow, object]], cfg: FCPConfig,
                    notes: Optional[List[dict]] = None) -> None:
    """Title, sub-title and the "label | value" lines, as on the filed IRPM page: two boxed
    columns, both centred, starting one blank row below the text above. No headings, unless the
    page has a LabelHeading and ValueHeading (Stock in the Open), printed in its HeadingStyle.
    The two columns are the same width (as on the filed page), wide enough for the longest entry.
    A Plain page is laid out as the filed RULE 8. MINIMUM PREMIUM page instead: no boxes, the lines
    straight under the text above, each label against the right of its column and its value
    against the left of the next ("All Policies:  $1,000.00"), each column as wide as its longest."""
    s = _styles(cfg)
    _write_titles(ws, page, s)
    label_width = value_width = 0
    top = heading_row(page)
    if page.list_headings:
        for c, text in enumerate(page.list_headings, start=1):
            _put_heading(ws, page, s, top, c, c, text, upright=False)
        tallest = max(len(t.split("\n")) for t in page.list_headings)
        ws.row_dimensions[top].height = _heading_height(cfg, tallest)
        label_width, value_width = (max(map(len, t.split("\n"))) for t in page.list_headings)
        top += 1
    for r, (row, value) in enumerate(lines, start=top):
        label, cell = ws.cell(r, 1, row.label), ws.cell(r, 2, value)
        for c in (label, cell):
            c.font, c.border, c.alignment = s["font"], s["box"], s["center"]
        if not (page.plain or page.list_headings):      # no column headings: the label heads its value
            label.font = s["heading"]
        if page.plain:
            label.border = cell.border = Border()
            label.alignment = Alignment(horizontal="right", vertical="bottom")
            cell.alignment = s["left"]
        if page.wording:                  # Alt+Enter in a Label: a second line, and the row is made taller
            label.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            tall = len(row.label.split("\n"))
            if tall > 1:
                ws.row_dimensions[r].height = round(cfg.formatting["FontSize"] * 1.3 * tall + 2, 2)
        cell.number_format = row.number_format
        label_width = max(label_width, len(row.label))
        value_width = max(value_width, len(_shown(value, row.number_format)))
        _check_format(notes, page, f"{_one_line(row.label).rstrip(':')}'s", [value], row.number_format, "Page Rows",
                      source="the Input File" if row.typed else "the ratebook")
    widths = (label_width, value_width) if page.plain else (max(label_width, value_width),) * 2
    for c, longest in zip(("A", "B"), widths):
        ws.column_dimensions[c].width = _width(longest)
    for c, width in zip(("A", "B"), page.widths):          # Wording: the widths typed on the Input File
        ws.column_dimensions[c].width = width


def write_blocks_page(ws, page: RatePage, blocks: List[Tuple[PageBlock, object]], cfg: FCPConfig,
                      notes: Optional[List[dict]] = None) -> None:
    """Title, sub-title and the 'Page Blocks' pieces one under another, all from column A, with one
    blank row between them (none under a text, which introduces what follows), as on the filed
    Equipment Dealers page. The blocks share the sheet's columns, each as wide as its longest entry."""
    s = _styles(cfg)
    _write_titles(ws, page, s)
    widths: Dict[int, int] = {}
    heights: Dict[int, int] = {}

    def put(r, c, value, number_format="General", align="center", heading=False):
        cell = ws.cell(r, c, value)
        cell.font, cell.border = s["heading" if heading else "font"], s["box"]
        cell.alignment = s["center"] if align == "center" else Alignment(horizontal=align, vertical="center")
        cell.number_format = _in_thousands(value, number_format)
        longest = max(len(t) for t in _shown(value, number_format).split("\n"))
        widths[c] = max(widths.get(c, 0), longest)

    r, previous = heading_row(page), None
    for block, content in blocks:
        if block.kind == "page break":
            # a new printed page, headed like the first: the title, its own sub-title, one blank row
            ws.row_breaks.append(Break(id=r - 1))
            ws.cell(r, 1, page.title or None).font = s["title"]
            ws.cell(r, 1).alignment = s["left"]
            r += 1
            for line in block.text.split("\n") if block.text else []:
                cell = ws.cell(r, 1, line.strip() or None)
                cell.font, cell.alignment = s["font"], s["left"]
                r += 1
            r, previous = r + 1, None
            continue
        if previous not in (None, "text") and not block.tight:
            r += 1
        previous = block.kind
        if block.kind == "text":
            for line in block.text.split("\n"):
                cell = ws.cell(r, 1, line.rstrip() or None)
                cell.font, cell.alignment = s["font"], s["left"]
                if block.bold:
                    cell.font = Font(name=s["font"].name, size=s["font"].size, bold=True)
                r += 1
        elif block.kind == "label":
            put(r, 1, block.text, heading=True)
            r += 1
        elif block.kind == "value":
            put(r, 1, block.text, heading=True)
            put(r, 2, content, block.row.number_format)
            _check_format(notes, page, f"{_one_line(block.text)}'s", [content], block.row.number_format, "Page Blocks")
            r += 1
        else:
            for c, col in enumerate(block.columns, start=1):
                if col.ratebook_column == BLANK_COLUMN:
                    continue
                _put_heading(ws, page, s, r, c, c, col.heading, upright=False)
                lines = col.heading.split("\n")
                widths[c] = max(widths.get(c, 0), *map(len, lines))
                heights[r] = max(heights.get(r, 1), len(lines))
            if page.heading_style == "regular" and heights.get(r, 1) > 1:
                # beside a two-line heading the one-line ones sit mid-height, as on the Tiering pages
                for cell in ws[r][:len(block.columns)]:
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            r += 1
            for values in content:
                for c, (col, value) in enumerate(zip(block.columns, values), start=1):
                    if col.ratebook_column != BLANK_COLUMN:
                        put(r, c, value, col.number_format, col.align)
                r += 1
            for c, col in enumerate(block.columns):
                _check_format(notes, page, f"the {col.heading} column's", [row[c] for row in content],
                              col.number_format, "Page Columns")
    if page.equal_widths:
        widths = dict.fromkeys(widths, max(widths.values()))
    for c, longest in widths.items():
        ws.column_dimensions[get_column_letter(c)].width = max(_width(longest), page.min_width)
    for c, width in enumerate(page.widths, start=1):       # widths typed on the Input File win
        ws.column_dimensions[get_column_letter(c)].width = width
    for row, lines in heights.items():
        ws.row_dimensions[row].height = _heading_height(cfg, lines)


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
    middle = Alignment(horizontal="center", vertical="center", wrap_text=True)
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
        put(first, c, heading, s["heading"], middle, to_row=last)
    put(first, 4, grid.construction_heading, s["heading"], middle, to_col=last_col)
    for c, col in enumerate(grid.rate_columns, start=4):
        put(first + 1, c, col.heading, s["heading"], middle, to_row=last)

    # One block per class, a heading whenever the group changes
    r, group, n = last + 1, "", len(grid.coverages)
    heights = {}
    side = s["box"].left
    for cls in grid.classes:
        if cls.group != group:
            put(r, 1, cls.group, s["heading"], middle, to_col=last_col)
            r, group = r + 1, cls.group
        put(r, 1, cls.description, s["font"], middle, to_row=r + n - 1)
        put(r, 2, _as_number(cls.code, "General"), s["font"], middle, to_row=r + n - 1)
        for k, cov in enumerate(grid.coverages):
            values = [cov.label] + [rates.get((cls.code, cov.code, col), grid.missing_text) for col in grid.rate_columns]
            for c, value in enumerate(values, start=3):
                cell = ws.cell(r + k, c, value)
                cell.font, cell.alignment = s["font"], s["center"]
                cell.border = Border(left=side, right=side, top=side if k == 0 else None,      # no line between
                                     bottom=side if k == n - 1 else None)                      # the coverages
                if c > 3:
                    cell.number_format = grid.number_format
        lines = len(cls.description.split("\n"))
        if lines > n:                                   # a long description needs more room than its coverages
            heights.update({r + k: line * lines / n for k in range(n)})
        r += n

    for row in range(1, r):
        ws.row_dimensions[row].height = heights.get(row, line + 2 if first <= row <= last else line)
    _check_format(notes, page, "the rates'", list(dict.fromkeys(rates.values())), grid.number_format, "Class Page Layout")

    # Widths: the widest line of text in each column; the construction columns are all alike
    def width(texts, headings=()) -> float:
        px = max(_text_px(t, bold, size) for bold, some in ((False, texts), (True, headings))
                 for text in some for t in str(text).split("\n"))
        return round((px * 1.06 + 8) / 7, 2)            # 7 pixels to a unit of column width
    shown = [_shown(v, grid.number_format) for v in rates.values()] + [grid.missing_text]
    widths = [width([c.description for c in grid.classes], [grid.description_heading]),
              width([c.code for c in grid.classes], [grid.class_heading]),
              width([c.label for c in grid.coverages], [grid.coverage_heading])]
    widths += [width(shown, [c.heading for c in grid.rate_columns])] * len(grid.rate_columns)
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
            "center": Alignment(horizontal="center", vertical="center")}


def _write_titles(ws, page: RatePage, s: Dict[str, object]) -> None:
    """Row 1 the title (bold, underlined), row 3 the sub-title if any (row 2 on a Plain or Together page); no gridlines."""
    ws.sheet_view.showGridLines = False
    ws.cell(TITLE_ROW, 1, page.title or None).font = s["title"]
    if page.label_title:
        ws.cell(TITLE_ROW, 1).font = Font(name=s["title"].name, size=s["title"].size, bold=True)
    ws.cell(TITLE_ROW, 1).alignment = s["left"]
    for r, line in enumerate(subtitle_lines(page), start=subtitle_row(page)):
        ws.cell(r, 1, line.strip() or None).font = s["font"]
        ws.cell(r, 1).alignment = s["left"]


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
    # Not with typed page breaks: each of those pages has its own title, and repeating the first would double it.
    if not ws.row_breaks.brk:
        ws.print_title_rows = "1:" + str(class_heading_rows(page)[1] if page.grid else
                                         heading_row(page) - 1 if page.is_list else table_heading_row(page))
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
    if ws.row_breaks.brk:                                  # Excel ignores typed page breaks on a fitted sheet
        ws.sheet_properties.pageSetUpPr.fitToPage = False
    ws.page_setup.firstPageNumber = page.first_page        # page numbers restart on every sheet (from 1 unless FirstPage)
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
