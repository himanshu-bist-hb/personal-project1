"""
config/constants.py
===================
Single source of truth for every project-wide constant.

RULE: If a value appears more than once across the project, it belongs here.

To change a file path, company name, margin, or format string:
  ► Change it HERE only.  Do not search for the raw value elsewhere.

HOW TO ADD A NEW LOB
  1. Add its Input File constant below (e.g.  GL_INPUT_FILE = "GL Input File.xlsx")
  2. Add its company codes + full names to the relevant dicts below (or create
     a new LOB-specific section if the company set is entirely different).
  3. Create GLRates.py and GLRatePages.py mirroring the BA equivalents.
  4. Wire into app.py.
"""

from pathlib import Path


# ===========================================================================
#  INPUT FILES
#  Change these to point at a different file — one place only.
# ===========================================================================

# The BA Input File is NOT optional.  It drives LCM mappings, state
# exceptions, base-rate sheet names, and more.  Must be in CWD or a
# full path must be given.
BA_INPUT_FILE: str = "BA/BA Input File.xlsx"

# Farm Auto uses the SAME input file as BA.
# If FA ever gets its own input file, change this constant only.
FA_INPUT_FILE: str = BA_INPUT_FILE


# ===========================================================================
#  NETWORK PATHS  (shared across all LoB files)
# ===========================================================================

CW_RATEBOOK_DEFAULT    = Path(r"M:\Actshare\Com\BA\CW Ratebook\BA CW Ratebook.xlsx")
FA_CW_RATEBOOK_DEFAULT = Path(r"M:\Actshare\Com\FA\CW Ratebook\FA CW Ratebook.xlsx")
NAICS_FILE             = Path(r"M:\Actshare\Com\BA\CW Ratebook\BA NAICS Codes and Definitions.xlsx")
NAICS_SHEET         = "NAICSDescriptions"
NAICS_SKIP_ROWS     = list(range(11))        # rows 0-10 are headers/branding


# ===========================================================================
#  RATEBOOK SHEET STRUCTURE
# ===========================================================================

DETAIL_SHEET       = "Rate Book Details"
DETAIL_STATE_ROW   = 3     # zero-based .iloc row index for state name
DETAIL_STATE_COL   = 4     # zero-based .iloc col index for state name
DETAIL_DATE_ROW    = 7     # zero-based .iloc row index for effective date
DETAIL_DATE_COL    = 4     # zero-based .iloc col index for effective date
DATE_FMT           = "%m-%d-%Y"

DATA_START_ROW     = 12    # real rate data starts here in every sheet
SHEET_ID_CELL      = "B6"  # human-readable table name lives in this cell
SKIP_SHEET_SUFFIX  = "RR"  # sheets whose A1 ends with this are skipped


# ===========================================================================
#  COMPANY CODES  →  FULL LEGAL NAMES
#  Used by overideFooter() and anywhere a display name is needed.
#  Add new company here; nowhere else.
# ===========================================================================

COMPANY_NAMES: dict[str, str] = {
    "NAFF":  "Nationwide Affinity Insurance Company of America",
    "NACO":  "Nationwide Assurance Company",
    "NGIC":  "Nationwide General Insurance Company",
    "CCMIC": "Colonial County Mutual Insurance Company",
    "HICNJ": "Harleysville Insurance Company of New Jersey",
    "NICOF": "Nationwide Insurance Company of Florida",
    "NMIC":  "Nationwide Mutual Insurance Company",
    "AICOA": "Allied Insurance Company of America",
    "NICOA": "Nationwide Insurance Company of America",
    "NPCIC": "Nationwide Property Casualty Insurance Company",
    "NWAG":  "Nationwide Agribusiness Insurance Company",
    "HIC":   "Harleysville Insurance Company",
    "APCIC": "Allied Property Casualty Insurance Company",
}

# Companies that belong to the Middle Market ratebook.
MM_COMPANIES: list[str] = ["AICOA", "NMIC", "NICOA", "NPCIC"]

# Companies that belong to the Small Market ratebook.
SM_COMPANIES: list[str] = ["NGIC", "NACO", "NAFF", "NICOF", "HICNJ", "CCMIC", "HIC", "APCIC"]

# Short numeric codes used when tab names exceed Excel's 31-char limit.
COMPANY_NUMBERS: dict[str, str] = {
    "NAFF":  "21",
    "NACO":  "27",
    "NGIC":  "25",
    "CCMIC": "12",
    "HICNJ": "G",
    "NICOF": "40",
    "NMIC":  "01",
    "AICOA": "32",
    "NICOA": "07",
    "NPCIC": "28",
    "NWAG":  "AG",
    "HIC":   "47",
    "APCIC": "03",
}


# ===========================================================================
#  STATE ABBREVIATIONS
# ===========================================================================

STATE_ABBREVIATIONS: dict[str, str] = {
    "Alabama": "AL", "Alaska": "AK", "Arizona": "AZ", "Arkansas": "AR",
    "California": "CA", "Colorado": "CO", "Connecticut": "CT",
    "Delaware": "DE", "District of Columbia": "DC", "Florida": "FL",
    "Georgia": "GA", "Hawaii": "HI", "Idaho": "ID", "Illinois": "IL",
    "Indiana": "IN", "Iowa": "IA", "Kansas": "KS", "Kentucky": "KY",
    "Louisiana": "LA", "Maine": "ME", "Maryland": "MD",
    "Massachusetts": "MA", "Michigan": "MI", "Minnesota": "MN",
    "Mississippi": "MS", "Missouri": "MO", "Montana": "MT",
    "Nebraska": "NE", "Nevada": "NV", "New Hampshire": "NH",
    "New Jersey": "NJ", "New Mexico": "NM", "New York": "NY",
    "North Carolina": "NC", "North Dakota": "ND", "Ohio": "OH",
    "Oklahoma": "OK", "Oregon": "OR", "Pennsylvania": "PA",
    "Rhode Island": "RI", "South Carolina": "SC", "South Dakota": "SD",
    "Tennessee": "TN", "Texas": "TX", "Utah": "UT", "Vermont": "VT",
    "Virginia": "VA", "Washington": "WA", "West Virginia": "WV",
    "Wisconsin": "WI", "Wyoming": "WY",
}


# ===========================================================================
#  EXCEL FORMATTING DEFAULTS
#  All format methods in ExcelSettingsBA.py read from here.
#  Change a margin or font ONCE here — every sheet picks it up automatically.
# ===========================================================================

FONT_NAME         = "Arial"
FONT_SIZE         = 10            # pt
LEFT_MARGIN       = 0.25          # inches
RIGHT_MARGIN      = 0.25
TOP_MARGIN        = 1.25
BOTTOM_MARGIN     = 0.95
HEADER_MARGIN     = 0.5
FOOTER_MARGIN     = 0.25
RATE_FORMAT       = "#,##0.000"
CURRENCY_FORMAT   = "$#,##0"
THIN_BORDER_COLOR = "C1C1C1"
PRINT_TITLE_ROWS  = "1:3"

# The fixed left-header text that appears on every printed page.
# Change here if the manual section ever changes.
HEADER_LEFT_TEXT  = "Commercial Lines Manual: Division One - Automobile"


# ===========================================================================
#  BOP (BUSINESS OWNERS POLICY)
#  Structural constants only. Everything a non-technical person might need
#  to edit (fonts/margins, header/footer text, per-table column widths and
#  sub-header labels, page-break rules, peril/building-code lookup tables)
#  lives in BOP_INPUT_FILE below instead — see BOP/bop_config.py.
# ===========================================================================

# The BOP Input File is the non-technical config surface for the BOP LOB.
# Mirrors BA_INPUT_FILE's "one file, many tabs" convention.
BOP_INPUT_FILE: str = "BOP/BOP Input File.xlsx"

# Ratebook company codes BOP accepts, in DETECT_ORDER (most-specific-first,
# same convention as Business Auto/Farm Auto's DETECT_ORDER in app.py).
# Files that match nothing default into the "NGIC" bucket.
BOP_DETECT_ORDER: list[str] = ["HICNJ", "NICOF", "NACO", "NAFF", "NGIC", "MM", "CW"]

# Territory Definitions workbook (network drive) — required for the All
# Programs page. Read once per run, sheet name = state abbreviation.
BOP_TERRITORY_DEFS_PATH = Path(
    r"\\Urbdat01.allied.nwie.net\Actuary\Actshare\Com\BOP\Territory Defs"
    r"\4 Territory Defs (By Peril Grid)\AllStatesDefinitionswLatLon.xlsx"
)

# Default CW (countrywide) ratebook — used automatically when the user
# doesn't upload their own CW file, same pattern as BA's CW_RATEBOOK_DEFAULT.
# PLACEHOLDER: this is a generic path, not the real network location — update
# it to the actual BOP countrywide ratebook path.
BOP_CW_RATEBOOK_DEFAULT = Path(r"M:\Actshare\Com\BOP\CW Ratebook\BOP CW Ratebook.xlsx")

# Earthquake Territory Definitions (network drive) — required for the
# Optional Coverages page's "Earthquake Territory Definitions" table only.
# One tab-separated file per state: "NWCE_<state>_ZIP_1223.txt". See
# BOP/BOPRatePages.py's load_eq_territory_defs().
BOP_EQ_TERRITORY_DEFS_DIR = Path(
    r"\\Urbdat01.allied.nwie.net\Actuary\Actshare\Com\BOP\Territory Defs"
    r"\4 Territory Defs (By Peril Grid)"
)


# ===========================================================================
#  FARM CP (FARM COMMERCIAL PROPERTY)
#  Everything a non-technical person might change (fonts, margins, header /
#  footer text, which rate pages there are, which ratebook sheet and columns
#  each one shows) lives in FCP_INPUT_FILE, not here: see FCP/fcp_config.py.
# ===========================================================================

FCP_INPUT_FILE: str = "FCP/FCP Input File.xlsx"


# ===========================================================================
#  CP (COMMERCIAL PROPERTY)
# ===========================================================================

# CP network files, relative to the Actshare root. The root is tried as the mapped
# drive first (what BA / BOP use) and then as the UNC path of the same share —
# whichever the machine can actually reach wins (see CP/CPRates.resolve_network_file).
CP_NETWORK_ROOTS = [
    Path(r"M:\Actshare"),
    Path(r"\\Urbdat01.allied.nwie.net\Actuary\Actshare"),
]

# Used automatically when the user doesn't upload their own CW ratebook.
# The CW ratebook differs by state. The folder holds one workbook per version, named
# like "CP7 - CW - 12012026 - 02012019.xlsx"; the LAST 8-digit group (MMDDYYYY) is the
# version that decides which states it serves (per the CLT team):
#   02012019 -> VT, KY          12012020 -> UT, MI, DE, TN, AL
#   04012018 -> NY              12012019 -> every other state
CP_CW_RATEBOOK_DIR_REL = r"Com\Property\Projects\CLT\CLT Rate Books\Official Ratebooks\CW Ratebooks"
CP_CW_VERSION_STATES = {
    "02012019": ("VT", "KY"),
    "12012020": ("UT", "MI", "DE", "TN", "AL"),
    "04012018": ("NY",),
}
CP_CW_VERSION_DEFAULT = "12012019"   # all states not listed above

# Grid longitude/latitude for the Territory sheet; "{st}" is the state abbreviation.
CP_TERRITORY_COORDS_REL = (r"Com\Property\Territory Defs (Independent).0\Development"
                           r"\R Shiny Interface\RShiny Smoothed Relativities\{st} Smoothed Relativities.xlsx")

# Tiering / LEAF / Age-of-Building pages for the Middle Market "Segmentation
# Removal" option.
CP_SEGMENTATION_REMOVAL_REL = r"Com\Jiang\Segmentation Removal Pages\Segmentation Removal Rate Pages.xlsx"

# CP upload slots, in filename-detection order (most-specific-first, first
# match wins). (key, label, regex matched against the upper-cased filename).
# Short codes (SM / MM / ATA / CW) need a delimiter on both sides — a plain
# substring check would match "COMMERCIAL", "SMALL" etc.
_CP_DELIM = r"(?:^|[ +\-_])%s(?:[ +\-_.]|$)"
CP_SLOTS: list[tuple[str, str, str]] = [
    ("HEX",   "Hex / Territory",         r"HEX|TERR"),
    ("ATA",   "Applies to All",          r"APPLIES|" + _CP_DELIM % "ATA"),
    ("CW",    "Countrywide",             r"COUNTRYWIDE|" + _CP_DELIM % "CW"),
    ("NICOF", "NICOF",                   r"NICOF"),
    ("NAFF",  "NAFF",                    r"NAFF"),
    ("NACO",  "NACO",                    r"NACO"),
    ("NGIC",  "NGIC",                    r"NGIC"),
    ("SM",    "Small Market",            r"SMALL|" + _CP_DELIM % "SM"),
    ("MM",    "Middle Market",           r"MIDDLE|" + _CP_DELIM % "MM"),
]
