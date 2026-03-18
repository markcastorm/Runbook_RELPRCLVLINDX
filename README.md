# RELPRCLVLINDX — Relative Price Level Index

SIMBA Automation Pipeline for the Eurostat **Purchasing Power Parities (PPPs), Price Level Indices and Real Expenditures** dataset (`PRC_PPP_IND`).

Extracts annual Price Level Index data (PLI_EU27_2020, GDP) for 21 countries/regions and produces SIMBA-standard DATA, META, and ZIP output files.

## Series (21)

| ISO3 | Description |
|------|-------------|
| EUE  | EA19 Euro area |
| BEL  | Belgium |
| BGR  | Bulgaria |
| CZE  | Czechia |
| FRA  | France |
| DEU  | Germany |
| GRC  | Greece |
| HUN  | Hungary |
| IRL  | Ireland |
| ITA  | Italy |
| JPN  | Japan |
| NLD  | Netherlands |
| NOR  | Norway |
| POL  | Poland |
| PRT  | Portugal |
| ESP  | Spain |
| SWE  | Sweden |
| CHE  | Switzerland |
| TUR  | Turkey (Turkiye) |
| GBR  | United Kingdom |
| USA  | United States |

## Pipeline

```
main.py → orchestrator.py
            ├── Step 1: scraper.py      — Download .xlsx from Eurostat
            ├── Step 2: extractor.py    — Parse Excel, match countries
            └── Step 3: file_generator.py — Generate DATA, META, ZIP
```

### Step 1 — Scraper (`scraper.py`)
- Uses Selenium with `selenium-stealth` to navigate the Eurostat Data Browser
- Handles cookie consent, opens the customisation modal
- Configures 5 dimension filters: geo (all), time (all), freq (Annual), na_item (PLI_EU27_2020), ppp_cat (GDP)
- Downloads the filtered dataset as `.xlsx`
- Supports headless (Docker) and visible (local dev) modes via `config.HEADLESS_MODE`

### Step 2 — Extractor (`extractor.py`)
- Dynamically parses the downloaded Excel file — no hardcoded row/column positions
- Auto-detects year header row, GEO label row, data start/end rows
- Handles alternating column spacing (Eurostat places years at every-other column)
- Matches GEO labels to SIMBA ISO3 codes via partial string matching
- Preserves decimal precision from the source

### Step 3 — File Generator (`file_generator.py`)
- **DATA file** (`.xls`): Row 0 = series codes, Row 1 = descriptions, Row 2+ = year data
- **META file** (`.xls`): 17 metadata columns, one row per series
- **ZIP file**: Bundles DATA and META
- Saves to timestamped output folder and copies to `output/latest/`

## File Structure

```
Runbook_RELPRCLVLINDX/
├── main.py              # Entry point
├── orchestrator.py      # Pipeline wiring
├── config.py            # All constants, paths, selectors, series definitions
├── scraper.py           # Selenium download automation
├── extractor.py         # Dynamic Excel parser
├── file_generator.py    # DATA/META/ZIP generator
├── downloads/           # Downloaded .xlsx files (timestamped subfolders)
└── output/              # Generated output files
    ├── YYYYMMDD_HHMMSS/ # Timestamped run output
    └── latest/          # Most recent output (always overwritten)
```

## Configuration (`config.py`)

All settings are centralised in `config.py`:

- **Paths**: `BASE_DIR`, `DOWNLOAD_DIR`, `OUTPUT_DIR`
- **Source**: `BASE_URL`, Eurostat filter configuration
- **Browser**: `HEADLESS_MODE`, timeouts, delays
- **Series**: `SERIES_DEFINITIONS` — 21 entries defining ISO3, GEO match key, and description
- **GEO matching**: `GEO_LABEL_TO_ISO3` — handles special cases (Turkiye, Euro area EA19)
- **Metadata**: `METADATA_COLUMNS`, `METADATA_DEFAULTS`
- **CSS Selectors**: `SELECTORS` — all Eurostat Data Browser selectors

## Usage

```bash
python main.py
```

Output:
```
downloads/<timestamp>/prc_ppp_ind__custom_XXXXX_page_spreadsheet.xlsx
output/<timestamp>/RELPRCLVLINDX_ANNUAL_DATA_<timestamp>.xls
output/<timestamp>/RELPRCLVLINDX_ANNUAL_META_<timestamp>.xls
output/<timestamp>/RELPRCLVLINDX_ANNUAL_<timestamp>.zip
output/latest/RELPRCLVLINDX_ANNUAL_DATA_latest.xls
output/latest/RELPRCLVLINDX_ANNUAL_META_latest.xls
output/latest/RELPRCLVLINDX_ANNUAL_latest.zip
```

## Dependencies

- `selenium`
- `selenium-stealth`
- `openpyxl`
- `xlwt`
- `pandas`
- Google Chrome + ChromeDriver

## Dynamic Behaviour

- **Years**: New data years are automatically picked up — no code changes needed
- **Countries**: Add/remove by editing `SERIES_DEFINITIONS` and `GEO_LABEL_TO_ISO3` in `config.py`
- **Excel layout**: Parser adapts to row/column position changes in Eurostat downloads
- **Filters**: Eurostat dimension filters are config-driven via `EUROSTAT_FILTERS`
