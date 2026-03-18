# extractor.py
# Dynamically parse the downloaded Eurostat Excel file and extract
# Price Level Index data mapped to the SIMBA series definitions.

import os
import logging
import pandas as pd

import config

logger = logging.getLogger(__name__)


class EurostatExcelParser:
    """
    Parses the downloaded Eurostat PRC_PPP_IND spreadsheet.

    The parser is fully dynamic:
      - It scans for the row that contains year headers.
      - It scans for the row labelled 'GEO (Labels)' to locate data start.
      - Year columns sit at alternating positions (B, D, F …) with blank
        spacer columns in between.  The parser detects this automatically.
      - GEO labels are matched to SIMBA ISO3 codes via partial string
        matching against config.GEO_LABEL_TO_ISO3.
      - Decimal precision from the source is preserved as-is.
    """

    def __init__(self):
        self.logger = logger

    # ─────────────────────────────────────────────────────────────────────
    # Internal helpers
    # ─────────────────────────────────────────────────────────────────────

    def _find_year_row_and_columns(self, ws):
        """
        Scan the worksheet to find the row containing year headers and
        return (year_row_index, {year: column_index}).

        Years are integers ≥ 1900 and ≤ 2100.
        """
        year_map = {}       # {year_int: col_idx}
        year_row = None

        for row_idx in range(1, min(ws.max_row + 1, 30)):
            candidate = {}
            for col_idx in range(1, ws.max_column + 1):
                val = ws.cell(row=row_idx, column=col_idx).value
                if val is None:
                    continue
                # Try to interpret as year
                try:
                    year = int(val)
                    if 1900 <= year <= 2100:
                        candidate[year] = col_idx
                except (ValueError, TypeError):
                    continue

            # Accept this row if it contains multiple plausible years
            if len(candidate) >= 3:
                year_map = candidate
                year_row = row_idx
                self.logger.info(
                    f'Year header row: {year_row}  |  '
                    f'{len(year_map)} years ({min(year_map)}–{max(year_map)})'
                )
                break

        if year_row is None:
            raise RuntimeError('Could not find year header row in the worksheet')

        return year_row, year_map

    def _find_data_start_row(self, ws, year_row):
        """
        Find the row where actual data begins.  Eurostat sheets have a
        'GEO (Labels)' row just before the data rows.  Data starts on
        the row immediately after that, or the first row after year_row
        that has a text value in column A and a numeric value in a year
        column.
        """
        for row_idx in range(year_row + 1, min(ws.max_row + 1, year_row + 10)):
            cell_a = ws.cell(row=row_idx, column=1).value
            if cell_a is not None:
                cell_str = str(cell_a).strip()
                if 'geo' in cell_str.lower() and 'label' in cell_str.lower():
                    # The next row is data
                    self.logger.info(
                        f'"GEO (Labels)" found at row {row_idx} — '
                        f'data starts at row {row_idx + 1}'
                    )
                    return row_idx + 1

        # Fallback: first row after year_row with text in col A
        data_start = year_row + 1
        for row_idx in range(year_row + 1, min(ws.max_row + 1, year_row + 10)):
            cell_a = ws.cell(row=row_idx, column=1).value
            if cell_a is not None and str(cell_a).strip():
                data_start = row_idx
                break

        self.logger.info(f'Data start row (fallback): {data_start}')
        return data_start

    def _find_data_end_row(self, ws, data_start):
        """
        Scan downward from data_start to find where data rows end.
        Data rows have a non-empty text value in column A that doesn't
        look like a footer ('Special value', etc.).
        """
        last_data_row = data_start
        for row_idx in range(data_start, ws.max_row + 1):
            cell_a = ws.cell(row=row_idx, column=1).value
            if cell_a is None or str(cell_a).strip() == '':
                break
            label = str(cell_a).strip().lower()
            if label in ('special value', ':'):
                break
            last_data_row = row_idx

        self.logger.info(
            f'Data rows: {data_start}–{last_data_row} '
            f'({last_data_row - data_start + 1} countries)'
        )
        return last_data_row

    def _match_geo_label(self, label):
        """
        Match a Eurostat GEO label to its SIMBA ISO3 code using
        partial/substring matching against config.GEO_LABEL_TO_ISO3.

        Returns the ISO3 code or None if no match.
        """
        if not label:
            return None
        label_lower = label.strip().lower()

        # Exact match first
        for key, iso3 in config.GEO_LABEL_TO_ISO3.items():
            if key == label_lower:
                return iso3

        # Partial match: does the label start with or contain the key?
        for key, iso3 in config.GEO_LABEL_TO_ISO3.items():
            if label_lower.startswith(key):
                return iso3

        # Reverse partial: does any key appear as a word in the label?
        for key, iso3 in config.GEO_LABEL_TO_ISO3.items():
            if key in label_lower:
                return iso3

        return None

    # ─────────────────────────────────────────────────────────────────────
    # Public API
    # ─────────────────────────────────────────────────────────────────────

    def parse_excel(self, file_path):
        """
        Parse the Eurostat downloaded .xlsx file and return a dict:

            {
                'data': {iso3: {year: value, ...}, ...},
                'years': [1995, 1996, ...],          # sorted
                'min_year': 1995,
                'max_year': 2024,
                'matched_countries': ['EUE', 'BEL', ...],
                'unmatched_labels': ['Some Unknown Geo', ...],
            }

        Values are kept as-is (float/int) — decimal precision is preserved.
        """
        self.logger.info(f'Parsing Eurostat Excel: {file_path}')

        import openpyxl
        wb = openpyxl.load_workbook(file_path, data_only=True)

        # Use the data sheet (usually "Sheet 1")
        sheet_name = None
        for name in wb.sheetnames:
            if name.lower() not in ('summary',):
                sheet_name = name
                break
        if sheet_name is None:
            sheet_name = wb.sheetnames[-1]

        self.logger.info(f'Using sheet: "{sheet_name}"')
        ws = wb[sheet_name]

        # 1. Find year row and year → column mapping
        year_row, year_map = self._find_year_row_and_columns(ws)

        # 2. Find data start and end rows
        data_start = self._find_data_start_row(ws, year_row)
        data_end = self._find_data_end_row(ws, data_start)

        # 3. Extract data for each GEO row
        all_data = {}           # {iso3: {year: value}}
        matched_countries = []
        unmatched_labels = []

        for row_idx in range(data_start, data_end + 1):
            geo_label = ws.cell(row=row_idx, column=1).value
            if geo_label is None:
                continue
            geo_label = str(geo_label).strip()

            iso3 = self._match_geo_label(geo_label)
            if iso3 is None:
                unmatched_labels.append(geo_label)
                continue

            # Skip if this iso3 is not in our target series
            if iso3 not in config.ISO3_TO_INDEX:
                continue

            # Extract year values
            row_data = {}
            for year, col_idx in year_map.items():
                cell_val = ws.cell(row=row_idx, column=col_idx).value
                if cell_val is None:
                    continue
                # Handle ':' or other non-numeric markers
                if isinstance(cell_val, str):
                    cell_val = cell_val.strip()
                    if cell_val in (':', '', 'n/a', '-'):
                        continue
                    try:
                        cell_val = float(cell_val)
                    except ValueError:
                        continue
                # Preserve as-is (float or int)
                row_data[year] = cell_val

            if row_data:
                all_data[iso3] = row_data
                matched_countries.append(iso3)
                self.logger.debug(
                    f'  {iso3} ({geo_label}): {len(row_data)} years'
                )

        wb.close()

        # Sort years
        all_years = set()
        for country_data in all_data.values():
            all_years.update(country_data.keys())
        sorted_years = sorted(all_years)

        if not sorted_years:
            raise RuntimeError('No data extracted from the file')

        min_year = sorted_years[0]
        max_year = sorted_years[-1]

        # Log summary
        self.logger.info(f'Extraction complete:')
        self.logger.info(f'  Matched countries: {len(matched_countries)}')
        self.logger.info(f'  Year range: {min_year}–{max_year} ({len(sorted_years)} years)')
        if unmatched_labels:
            self.logger.info(f'  Unmatched GEO labels (skipped): {len(unmatched_labels)}')
            self.logger.debug(f'  Unmatched: {unmatched_labels[:10]}')

        # Validate against required series
        required = set(config.SERIES_COUNTRY_CODES)
        found = set(matched_countries)
        missing = required - found
        if missing:
            self.logger.warning(
                f'Missing countries in downloaded data: {sorted(missing)}'
            )

        return {
            'data': all_data,
            'years': sorted_years,
            'min_year': min_year,
            'max_year': max_year,
            'matched_countries': matched_countries,
            'unmatched_labels': unmatched_labels,
        }
