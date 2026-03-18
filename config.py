# config.py
# RELPRCLVLINDX — Relative Price Level Index (Eurostat PPP/PLI)
# All constants, paths, column mappings, and settings

import os
from datetime import datetime

# ── Paths ─────────────────────────────────────────────────────────────────────
BASE_DIR      = os.path.dirname(os.path.abspath(__file__))
DOWNLOAD_DIR  = os.path.join(BASE_DIR, 'downloads')
OUTPUT_DIR    = os.path.join(BASE_DIR, 'output')

# ── Timestamped folders ──────────────────────────────────────────────────────
RUN_TIMESTAMP = datetime.now().strftime('%Y%m%d_%H%M%S')

# Timestamped sub-folders for each run
DOWNLOAD_RUN_DIR = os.path.join(DOWNLOAD_DIR, RUN_TIMESTAMP)
OUTPUT_RUN_DIR   = os.path.join(OUTPUT_DIR, RUN_TIMESTAMP)

# Latest folder — always holds the most recent output
LATEST_OUTPUT_DIR = os.path.join(OUTPUT_DIR, 'latest')

# ── Source ────────────────────────────────────────────────────────────────────
BASE_URL = (
    'https://ec.europa.eu/eurostat/databrowser/view/'
    'PRC_PPP_IND/default/table?lang=en&category=prc.prc_ppp'
)

PROVIDER_NAME   = 'Eurostat'
DATASET_NAME    = 'RELPRCLVLINDX'
DATA_UNIT       = 'INDEX'

# ── Browser ───────────────────────────────────────────────────────────────────
HEADLESS_MODE   = True          # always True — Docker has no display
WAIT_TIMEOUT    = 60
PAGE_LOAD_DELAY = 5
DOWNLOAD_WAIT_TIME = 120        # Eurostat compiles the file before download

# ── Output filenames (no timestamps in the filename itself) ──────────────────
DATA_FILE_PATTERN = 'RELPRCLVLINDX_ANNUAL_DATA_{timestamp}.xls'
META_FILE_PATTERN = 'RELPRCLVLINDX_ANNUAL_META_{timestamp}.xls'
ZIP_FILE_PATTERN  = 'RELPRCLVLINDX_ANNUAL_{timestamp}.zip'

# ── Download settings ────────────────────────────────────────────────────────
MAX_DOWNLOAD_RETRIES = 3
RETRY_DELAY          = 3.0

# =============================================================================
# EUROSTAT FILTER CONFIGURATION
# =============================================================================

# Dimension filters applied in the Eurostat customisation modal
EUROSTAT_FILTERS = {
    # Geopolitical entity (reporting) [geo]  → Select ALL
    'geo': 'select_all',

    # Time [time]  → Select ALL
    'time': 'select_all',

    # Time frequency [freq]  → Annual only
    'freq': ['A'],

    # National accounts indicator (ESA 2010) [na_item]  → PLI_EU27_2020 only
    'na_item': ['PLI_EU27_2020'],

    # Analytical categories for PPPs [ppp_cat]  → GDP only
    'ppp_cat': ['GDP'],
}

# Download modal settings
DOWNLOAD_FORMAT     = 'xlsx'        # Spreadsheet (.xlsx)
DOWNLOAD_SCOPE      = 'pageViewData'  # Only displayed dimensions
ADD_SUMMARY_SHEET   = True

# =============================================================================
# CSS SELECTORS — Eurostat Data Browser
# =============================================================================

SELECTORS = {
    # Cookie consent
    'cookie_accept': 'a[href="#accept"].wt-ecl-button',

    # "Customise your dataset" edit pencil icon buttons
    'edit_button': 'button.iconButton.ecl-button--icon-only.ecl-button--tertiary',

    # Dimension tabs inside the customisation modal
    'dimension_tab_by_label': (
        'mat-button-toggle .dimension-button .label'
    ),

    # Dimension tab by code  (e.g. [geo], [time], [na_item], [ppp_cat], [freq])
    'dimension_code': '.code-and-count span[aria-hidden="true"]',

    # Select all / Unselect all buttons
    'select_all_btn':   'button.ecl-button--secondary span.ecl-button__label',
    'unselect_all_btn': 'button.ecl-button--secondary span.ecl-button__label',

    # List option items in the selection list
    'list_option': 'mat-list-option',
    'list_option_code': '.dimension-position-code',
    'list_option_label': '.truncate-text',

    # "Save and go to data view" button
    'save_button': 'button.ecl-button--primary.ecl-modal__button',

    # AG-Grid data table
    'ag_grid': '.ag-root',

    # Download toolbar button (icon-download)
    'download_toolbar_btn': 'dbr-visu-download-button button',

    # Download modal
    'download_format_select': 'select#data_format',
    'download_scope_select': 'select#data_data-scope',
    'download_summary_checkbox': 'input#xlsx_front-page',
    'download_confirm_btn': (
        'footer.ecl-modal__footer button.ecl-button--primary'
    ),
}

# =============================================================================
# COUNTRY / SERIES DEFINITIONS  (absolute — exact order matters)
# =============================================================================

# Each entry: (simba_iso3, eurostat_geo_key, description_label)
# eurostat_geo_key is used for partial-matching against the downloaded GEO labels
# description_label is the exact text for the DATA row-2 and META DESCRIPTION

_DESC_SUFFIX = (
    ': Purchasing power parities (PPPs), price level indices '
    'and real expenditures for ESA 2010 aggregates'
)

SERIES_DEFINITIONS = [
    # (SIMBA ISO3, Eurostat GEO match key, Description prefix)
    ('EUE', 'Euro area',        'EA19 Euro area'),
    ('BEL', 'Belgium',          'Belgium BE'),
    ('BGR', 'Bulgaria',         'Bulgaria BG'),
    ('CZE', 'Czechia',          'Czech CZ'),
    ('FRA', 'France',           'France FR'),
    ('DEU', 'Germany',          'Germany DE'),
    ('GRC', 'Greece',           'Greece EL'),
    ('HUN', 'Hungary',          'Hungary HU'),
    ('IRL', 'Ireland',          'Ireland IE'),
    ('ITA', 'Italy',            'Italy IT'),
    ('JPN', 'Japan',            'Japan JP'),
    ('NLD', 'Netherlands',      'Netherlands NL'),
    ('NOR', 'Norway',           'Norway NO'),
    ('POL', 'Poland',           'Poland PL'),
    ('PRT', 'Portugal',         'Portugal PT'),
    ('ESP', 'Spain',            'Spain ES'),
    ('SWE', 'Sweden',           'Sweden SE'),
    ('CHE', 'Switzerland',      'Switzerland CH'),
    ('TUR', 'Turkey',           'Turkey TR'),
    ('GBR', 'United Kingdom',   'United Kingdom UK'),
    ('USA', 'United States',    'United States US'),
]

# Derived lookup structures
SERIES_CODES = [
    f'{iso3}.{DATASET_NAME}.A' for iso3, _, _ in SERIES_DEFINITIONS
]

SERIES_CODE_MNEMONICS = [
    f'{iso3}.{DATASET_NAME}' for iso3, _, _ in SERIES_DEFINITIONS
]

SERIES_DESCRIPTIONS = [
    f'{desc_prefix}{_DESC_SUFFIX}' for _, _, desc_prefix in SERIES_DEFINITIONS
]

SERIES_COUNTRY_CODES = [
    iso3 for iso3, _, _ in SERIES_DEFINITIONS
]

# Mapping from Eurostat GEO label (lowercase partial match) → SIMBA ISO3
# Built from SERIES_DEFINITIONS with manual overrides for tricky labels:
#   - Euro area: must match "Euro area - 19" (EA19), not EA20 or others
#   - Turkey: Eurostat now uses "Türkiye" (with ü), not "Turkey"
GEO_LABEL_TO_ISO3 = {
    geo_key.lower(): iso3 for iso3, geo_key, _ in SERIES_DEFINITIONS
}
# Override: Euro area — match the EA19 variant specifically
GEO_LABEL_TO_ISO3['euro area - 19'] = 'EUE'
del GEO_LABEL_TO_ISO3['euro area']  # remove the generic key
# Override: Turkey — Eurostat uses "Türkiye"
GEO_LABEL_TO_ISO3['türkiye'] = 'TUR'

# ISO3 → index position in output (for ordering)
ISO3_TO_INDEX = {
    iso3: idx for idx, (iso3, _, _) in enumerate(SERIES_DEFINITIONS)
}

# =============================================================================
# META FILE CONFIGURATION
# =============================================================================

METADATA_COLUMNS = [
    'CODE',
    'CODE_MNEMONIC',
    'DESCRIPTION',
    'FREQUENCY',
    'MULTIPLIER',
    'AGGREGATION_TYPE',
    'UNIT_TYPE',
    'DATA_TYPE',
    'DATA_UNIT',
    'SEASONALLY_ADJUSTED',
    'ANNUALIZED',
    'PROVIDER_MEASURE_URL',
    'PROVIDER',
    'SOURCE',
    'SOURCE_DESCRIPTION',
    'COUNTRY',
    'DATASET',
]

METADATA_DEFAULTS = {
    'FREQUENCY':            'A',
    'MULTIPLIER':           0.0,
    'AGGREGATION_TYPE':     'END_OF_PERIOD',
    'UNIT_TYPE':            'LEVEL',
    'DATA_TYPE':            'INDEX',
    'DATA_UNIT':            DATA_UNIT,
    'SEASONALLY_ADJUSTED':  'NSA',
    'ANNUALIZED':           False,
    'PROVIDER_MEASURE_URL': BASE_URL,
    'PROVIDER':             'AfricaAI',
    'SOURCE':               'EUROSTAT',
    'SOURCE_DESCRIPTION':   PROVIDER_NAME,
    'DATASET':              DATASET_NAME,
}
