# SIMBA Automation — Script Builder Prompt

Copy and paste this prompt when asking an AI to build a new script for the SIMBA pipeline.
Replace the placeholders in [SQUARE BRACKETS] with the actual job details.

---

## PROMPT

You are building a Python web scraping / data extraction script for the **SIMBA Automation Pipeline**.

---

### WHAT THE SCRIPT MUST DO

[DESCRIBE WHAT THE SCRIPT SHOULD SCRAPE OR PROCESS AND WHAT THE OUTPUT SHOULD LOOK LIKE]

Example:

> Download the latest monthly PDF from https://example.com/reports, extract the data table,
> and write it to an Excel file with two header rows.

---

### RUNTIME ENVIRONMENT

The script is **developed on Windows** but **runs inside a Docker container on Linux Ubuntu**.
Never use Windows-only code paths as the default. All file paths must use `os.path.join()`.

**Docker image available packages (already installed — do NOT add to requirements.txt):**

- Python 3.11
- selenium, undetected-chromedriver, selenium-stealth
- playwright, playwright-stealth  ← prefer over Selenium for JS-heavy sites
- pandas, numpy, openpyxl, xlrd, xlwt, xlsxwriter, xlwings
- requests, beautifulsoup4, lxml, html5lib
- pdfplumber, pymupdf (fitz), PyPDF2, camelot-py, pdf2image, pytesseract
- python-docx, python-dateutil
- Pillow, opencv-python-headless, easyocr
- Google Chrome stable (headless) + Chromium (for Playwright)

**Docker mounts at runtime:**

- Script folder → `/app`  (all imports must be relative, e.g. `from config import ...`)
- Output folder → `/app/output`
- Entry point: `python main.py`

**Environment variables set by Docker:**

- `PYTHONUNBUFFERED=1`
- `PLAYWRIGHT_BROWSERS_PATH=/ms-playwright`
- `HOME=/tmp` (set at runtime — never rely on HOME for file paths)

---

### MANDATORY FILE STRUCTURE

Every script must follow this exact structure inside `SCRIPTS/<Frequency> Jobs/<JOB_NAME>/`:

```
<JOB_NAME>/
├── config.py        ← all constants, paths, settings
├── scraper.py       ← download / browser automation only
├── extractor.py     ← parse and transform raw data into a DataFrame
├── orchestrator.py  ← wires everything together, returns 0/1
└── main.py          ← one-liner entry point
```

---

### FILE SKELETONS

Use these exact skeletons. Fill in the logic — do not change the structure.

---

#### `config.py`

```python
import os

# ── Paths ─────────────────────────────────────────────────────────────────────
BASE_DIR     = os.path.dirname(os.path.abspath(__file__))
DOWNLOAD_DIR = os.path.join(BASE_DIR, 'downloads')
OUTPUT_DIR   = os.path.join(BASE_DIR, 'output')

# ── Source ────────────────────────────────────────────────────────────────────
BASE_URL = '[TARGET URL]'

# ── Browser ───────────────────────────────────────────────────────────────────
HEADLESS_MODE  = True   # always True — Docker has no display
WAIT_TIMEOUT   = 60

# ── Output ────────────────────────────────────────────────────────────────────
OUTPUT_FILENAME = '[JOBNAME]_DATA_.xlsx'   # no timestamps

# ── Column headers / mappings (add as needed) ─────────────────────────────────
HEADERS = [
    # '[COLUMN_1]', '[COLUMN_2]', ...
]
```

---

#### `scraper.py`

```python
import os
import sys
import time
import logging
import subprocess

import config

logger = logging.getLogger(__name__)


def get_chrome_version():
    """Detect Chrome major version — works on Windows (dev) and Linux (Docker)."""
    if sys.platform == 'win32':
        try:
            import winreg
            key = winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                 r'Software\Google\Chrome\BLBeacon')
            return winreg.QueryValueEx(key, 'version')[0].split('.')[0]
        except Exception:
            pass
    for cmd in ['google-chrome', 'google-chrome-stable', 'chromium', 'chromium-browser']:
        try:
            out = subprocess.check_output([cmd, '--version'],
                                          stderr=subprocess.DEVNULL).decode()
            return out.strip().split()[-1].split('.')[0]
        except Exception:
            continue
    return None


def try_direct_download():
    """
    Attempt download via requests + BeautifulSoup (no bot detection, fastest).
    Returns local file path on success, None on failure.
    """
    # [IMPLEMENT: fetch page, find download link, save to config.DOWNLOAD_DIR]
    return None


def try_playwright_download():
    """
    Attempt download via Playwright (handles JS-rendered pages).
    Returns local file path on success, None on failure.
    """
    # [IMPLEMENT if site is JS-heavy]
    return None


def try_selenium_download():
    """
    Attempt download via undetected_chromedriver (last resort).
    Returns local file path on success, None on failure.
    """
    # [IMPLEMENT as fallback]
    return None


def download():
    """
    Try each download strategy in order. Returns local file path or raises.
    """
    os.makedirs(config.DOWNLOAD_DIR, exist_ok=True)

    logger.info("Trying direct download...")
    path = try_direct_download()
    if path:
        return path

    logger.info("Trying Playwright...")
    path = try_playwright_download()
    if path:
        return path

    logger.info("Trying Selenium...")
    path = try_selenium_download()
    if path:
        return path

    raise RuntimeError("All download strategies failed")
```

---

#### `extractor.py`

```python
import os
import logging
import pandas as pd

import config

logger = logging.getLogger(__name__)


def extract(file_path: str) -> pd.DataFrame:
    """
    Parse the raw downloaded file and return a clean DataFrame.
    All column names and mappings must come from config.py.
    """
    logger.info(f"Extracting data from: {file_path}")

    # [IMPLEMENT: read file, clean, map columns using config.HEADERS etc.]
    df = pd.DataFrame()

    logger.info(f"Extracted {len(df)} rows")
    return df


def write_excel(df: pd.DataFrame):
    """Save DataFrame to the fixed output filename — no timestamps."""
    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    out_path = os.path.join(config.OUTPUT_DIR, config.OUTPUT_FILENAME)

    # If incremental (append mode): load existing file and merge before saving
    # existing = pd.read_excel(out_path) if os.path.exists(out_path) else pd.DataFrame()
    # df = pd.concat([existing, df]).drop_duplicates().reset_index(drop=True)

    df.to_excel(out_path, index=False)
    logger.info(f"Output written → {out_path}")
    return out_path
```

---

#### `orchestrator.py`

```python
import sys
import logging

import config
from scraper import download
from extractor import extract, write_excel

logger = logging.getLogger(__name__)


def main():
    """Run the full pipeline. Returns 0 on success, 1 on failure."""
    logging.basicConfig(
        stream=sys.stdout,
        level=logging.INFO,
        format='%(asctime)s [%(levelname)s] %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S',
    )

    try:
        logger.info("=== [JOBNAME] pipeline started ===")

        logger.info("Step 1: Downloading...")
        file_path = download()

        logger.info("Step 2: Extracting...")
        df = extract(file_path)

        if df.empty:
            logger.error("No data extracted — aborting")
            return 1

        logger.info("Step 3: Writing output...")
        write_excel(df)

        logger.info("=== [JOBNAME] pipeline completed successfully ===")
        return 0

    except Exception as e:
        logger.exception(f"Pipeline failed: {e}")
        return 1
```

---

#### `main.py`

```python
#!/usr/bin/env python3
import sys
from orchestrator import main

if __name__ == '__main__':
    sys.exit(main())
```

---

### OUTPUT FILE RULES

- Output directory: `config.OUTPUT_DIR` → maps to `/app/output` in Docker
- Filename: fixed, no timestamp — e.g. `JOBNAME_DATA_.xlsx`
- Format: `.xlsx` via `openpyxl`
- If the job is **incremental** (appends new data over time): load existing file first,
  append new rows, save back to the same filename

---

### CRON CONFIG ENTRY

After building the script, provide the JSON entry to add to `configs/<frequency>.json`:

```json
{
  "name": "[JOB_NAME]",
  "enabled": true,
  "schedule": {
    "days_of_week": ["monday", "thursday"],
    "hour": 15,
    "minute": 0
  },
  "description": "[One line description of what this job does]"
}
```

Default schedule times by frequency:

- Daily      → any time (specify)
- Weekly     → Monday, `hour: 6`
- Monthly    → Monday + Thursday, `hour: 15`
- Quarterly  → Monday + Thursday, `hour: 15`
- Annually   → Monday + Thursday, `hour: 15`

---

### Must remember -output  should have timestamped folders for every run and latest folder that always contain the latest files  on every run   downloads  folder should has timestamped subfolders for every run

remember my file generator files meta ,data and zip

### THINGS TO NEVER DO

- ❌ Do NOT use `logger_setup.py` — use `logging.basicConfig(stream=sys.stdout, ...)`
- ❌ Do NOT put timestamps in output filenames
- ❌ Do NOT use `winreg` without a Linux fallback
- ❌ Do NOT hardcode absolute paths — always use `os.path.join(BASE_DIR, ...)`
- ❌ Do NOT `pip install` anything — all packages are pre-installed in the Docker image
- ❌ Do NOT create a `requirements.txt`
- ❌ Do NOT use `os.getcwd()` — use `os.path.dirname(os.path.abspath(__file__))`
- ❌ Do NOT use `HEADLESS_MODE = False` — there is no display in Docker

---

### EXAMPLE JOB NAME

`[JOB_NAME]` = e.g. `FDICBF`, `NHP`, `TSPD`
Script lives at: `SCRIPTS/Monthly Jobs/[JOB_NAME]/`
Output goes to:  `SIMBA/MONTHLY/[JOB_NAME]/` (mounted as `/app/output`)
