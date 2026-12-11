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
#     row 3   Sub-title
#     row 4   column headings          bold, boxed, centred
#     row 5+  the table                boxed, centred, flush left on the page
# with the same header, footer, fonts and margins (all set in the Input File).
#
# To add a rate page that is a plain ratebook table: add it to the Input File,
# no code. A page that needs calculations would get its own build function
# here, called from build_workbook().
# ==============================================================================

import logging
from dataclasses import dataclass
from datetime import date
from typing import Callable, Dict, Iterable, Optional

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.styles.borders import Border, Side
from openpyxl.utils import get_column_letter

from config.constants import (DATE_FMT, DETAIL_DATE_COL, DETAIL_DATE_ROW, DETAIL_SHEET,
                              DETAIL_STATE_COL, DETAIL_STATE_ROW, STATE_ABBREVIATIONS)
from CP.CPRates import _widen_print_area_for_titles      # same print-area rule as the CP pages
from .fcp_config import FCPConfig, RatePage

logger = logging.getLogger(__name__)

TITLE_ROW, SUBTITLE_ROW, HEADING_ROW = 1, 3, 4      # row 2 is the blank spacer
_HEADER_SEARCH_ROWS = 40                            # how far down a ratebook sheet to look for the headings
_FOOTER_LINE_INCHES = 0.14                          # one 8pt footer line, with leading (as CP)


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


def missing_sheets(ratebook: pd.ExcelFile, pages: Iterable[RatePage]) -> Dict[str, str]:
    """{page tab: ratebook sheet} for every page whose ratebook sheet is not in this ratebook."""
    return {p.tab: p.ratebook_sheet for p in pages if p.ratebook_sheet not in ratebook.sheet_names}


def _clean(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if hasattr(v, "item"):                    # numpy number -> plain Python number
        v = v.item()
    if isinstance(v, str):
        v = v.strip()
        return v or None
    return v


def read_table(ratebook: pd.ExcelFile, page: RatePage) -> pd.DataFrame:
    """The page's columns from its ratebook sheet, headed with the rate-page headings.

    The heading row is found by name (the row that has every RatebookColumn), so it does not
    matter how many description rows the ratebook has above the table."""
    where = f"the '{page.ratebook_sheet}' sheet (for the {page.tab} page)"
    raw = pd.read_excel(ratebook, sheet_name=page.ratebook_sheet, header=None, dtype=object)
    wanted = [c.ratebook_column for c in page.columns]
    for i in range(min(len(raw), _HEADER_SEARCH_ROWS)):
        names = [str(_clean(v) or "") for v in raw.iloc[i]]
        if all(w in names for w in wanted):
            break
    else:
        raise ValueError(f"Could not find the column(s) {', '.join(wanted)} in {where}. "
                         "Check the RatebookColumn names on the FCP Input File's 'Page Columns' tab.")
    positions = [names.index(w) for w in wanted]
    rows = [[_clean(v) for v in r] for r in raw.iloc[i + 1:, positions].itertuples(index=False)]
    rows = [r for r in rows if any(v is not None for v in r)]
    if not rows:
        raise ValueError(f"There are no values under the column(s) {', '.join(wanted)} in {where}.")
    return pd.DataFrame(rows, columns=[c.heading for c in page.columns], dtype=object)


# ==============================================================================
#  WRITING THE WORKBOOK
# ==============================================================================

def build_workbook(ratebook: pd.ExcelFile, info: RatebookInfo, pages: Iterable[RatePage], cfg: FCPConfig,
                   progress: Optional[Callable[[str], None]] = None) -> Workbook:
    """Index sheet + one sheet per page, in the Input File's order."""
    say = progress or (lambda _msg: None)
    wb = Workbook()
    wb.active.title = "Index"
    for page in pages:
        say(f"Building {page.tab}")
        try:
            table = read_table(ratebook, page)
        except ValueError:
            raise
        except Exception as exc:                            # unexpected: still say which page
            raise ValueError(f"Could not read the {page.tab} page from the ratebook: {exc}") from exc
        ws = wb.create_sheet(page.tab)
        write_page(ws, page, table, cfg)
        page_setup(ws, info, cfg)
    _fill_index(wb, cfg)
    wb.active = wb["Index"]
    return wb


def write_page(ws, page: RatePage, table: pd.DataFrame, cfg: FCPConfig) -> None:
    """Title, sub-title and the boxed table (see the layout at the top of this file)."""
    f = cfg.formatting
    font = Font(name=f["FontName"], size=f["FontSize"])
    bold = Font(name=f["FontName"], size=f["FontSize"], bold=True)
    title_font = Font(name=f["FontName"], size=f["FontSize"], bold=True, underline="single")
    side = Side(border_style="thin", color="FF" + f["BorderColor"])
    box = Border(left=side, right=side, top=side, bottom=side)
    left = Alignment(horizontal="left", vertical="bottom")
    center = Alignment(horizontal="center", vertical="bottom")

    ws.sheet_view.showGridLines = False
    ws.cell(TITLE_ROW, 1, page.title or None).font = title_font
    ws.cell(TITLE_ROW, 1).alignment = left
    ws.cell(SUBTITLE_ROW, 1, page.subtitle or None).font = font
    ws.cell(SUBTITLE_ROW, 1).alignment = left

    widths = []
    for c, col in enumerate(page.columns, start=1):
        cell = ws.cell(HEADING_ROW, c, col.heading)
        cell.font, cell.border, cell.alignment = bold, box, center
        longest = len(col.heading)
        for r, value in enumerate(table.iloc[:, c - 1], start=HEADING_ROW + 1):
            cell = ws.cell(r, c, value)
            cell.font, cell.border, cell.alignment = font, box, center
            cell.number_format = col.number_format
            longest = max(longest, len(_shown(value, col.number_format)))
        widths.append(longest)
    for c, longest in enumerate(widths, start=1):          # same column-width rule as the CP pages
        ws.column_dimensions[get_column_letter(c)].width = (longest + 2) * 1.2


def page_setup(ws, info: RatebookInfo, cfg: FCPConfig) -> None:
    """Print settings, header and footer: the same as the CP pages, values from the Input File."""
    f, hf = cfg.formatting, cfg.header_footer
    values = {"state": info.state, "state_abb": info.state_abb,
              "effective": info.effective.strftime(cfg.date_format)}

    ws.print_title_rows = f"1:{HEADING_ROW}"
    ws.print_area = f"A1:{get_column_letter(ws.max_column)}{ws.max_row + 1}"
    _widen_print_area_for_titles(ws)                       # a long title must not be cut off in the PDF
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1                           # all columns on the page width ...
    ws.page_setup.fitToHeight = 0                          # ... and as many pages tall as needed
    ws.page_setup.firstPageNumber = 1                      # page numbers restart on every sheet
    ws.page_setup.useFirstPageNumber = True
    ws.print_options.horizontalCentered = False            # flush left, like the other LOBs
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


def _shown(value, number_format: str) -> str:
    """Roughly how a value looks in Excel with this number format (only used for column widths)."""
    if isinstance(value, bool) or not isinstance(value, (int, float)) or number_format == "General":
        return "" if value is None else str(value)
    fmt = number_format.split(";")[0]
    decimals = len(fmt.split(".")[1].rstrip("%")) if "." in fmt else 0
    text = f"{value * (100 if '%' in fmt else 1):{',' if ',' in fmt else ''}.{decimals}f}"
    return ("$" if "$" in fmt else "") + text + ("%" if "%" in fmt else "")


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
