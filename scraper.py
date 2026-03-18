# scraper.py
# Downloads the Eurostat PRC_PPP_IND dataset as an Excel spreadsheet
# using Selenium with stealth to mimic human interaction.

import os
import sys
import time
import glob
import logging
import subprocess

import config

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# Chrome version detection (Windows dev + Linux Docker)
# ─────────────────────────────────────────────────────────────────────────────

def get_chrome_version():
    """Detect Chrome major version — works on Windows (dev) and Linux (Docker)."""
    if sys.platform == 'win32':
        try:
            import winreg
            key = winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r'Software\Google\Chrome\BLBeacon',
            )
            return winreg.QueryValueEx(key, 'version')[0].split('.')[0]
        except Exception:
            pass
    for cmd in ['google-chrome', 'google-chrome-stable',
                'chromium', 'chromium-browser']:
        try:
            out = subprocess.check_output(
                [cmd, '--version'], stderr=subprocess.DEVNULL
            ).decode()
            return out.strip().split()[-1].split('.')[0]
        except Exception:
            continue
    return None


# ─────────────────────────────────────────────────────────────────────────────
# Helper: wait utilities
# ─────────────────────────────────────────────────────────────────────────────

def _human_delay(lo=0.4, hi=1.2):
    """Small random pause to mimic human speed."""
    import random
    time.sleep(random.uniform(lo, hi))


def _wait_and_click(driver, by, value, timeout=None, description='element'):
    """Wait for an element to be clickable, scroll into view, then click."""
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC

    timeout = timeout or config.WAIT_TIMEOUT
    wait = WebDriverWait(driver, timeout)
    el = wait.until(EC.element_to_be_clickable((by, value)))
    driver.execute_script('arguments[0].scrollIntoView({block:"center"});', el)
    _human_delay()
    el.click()
    logger.debug(f'Clicked: {description}')
    return el


def _wait_for(driver, by, value, timeout=None, description='element'):
    """Wait for element presence and return it."""
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC

    timeout = timeout or config.WAIT_TIMEOUT
    wait = WebDriverWait(driver, timeout)
    el = wait.until(EC.presence_of_element_located((by, value)))
    logger.debug(f'Found: {description}')
    return el


# ─────────────────────────────────────────────────────────────────────────────
# Main scraper
# ─────────────────────────────────────────────────────────────────────────────

def _build_driver(download_dir):
    """Create a Selenium stealth Chrome driver."""
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.chrome.service import Service
    try:
        from selenium_stealth import stealth
    except ImportError:
        stealth = None

    abs_dl = os.path.abspath(download_dir)
    os.makedirs(abs_dl, exist_ok=True)

    opts = Options()
    if config.HEADLESS_MODE:
        opts.add_argument('--headless=new')
        opts.add_argument('--disable-gpu')

    opts.add_argument('--no-sandbox')
    opts.add_argument('--disable-dev-shm-usage')
    opts.add_argument('--window-size=1920,1080')
    opts.add_argument('--disable-blink-features=AutomationControlled')
    opts.add_argument(
        'user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
        'AppleWebKit/537.36 (KHTML, like Gecko) '
        'Chrome/131.0.0.0 Safari/537.36'
    )

    prefs = {
        'download.default_directory': abs_dl,
        'download.prompt_for_download': False,
        'download.directory_upgrade': True,
        'safebrowsing.enabled': False,
    }
    opts.add_experimental_option('prefs', prefs)
    opts.add_experimental_option('excludeSwitches', ['enable-automation'])
    opts.add_experimental_option('useAutomationExtension', False)

    driver = webdriver.Chrome(options=opts)
    driver.set_page_load_timeout(config.WAIT_TIMEOUT * 2)

    # Apply selenium-stealth if available
    if stealth is not None:
        stealth(
            driver,
            languages=['en-US', 'en'],
            vendor='Google Inc.',
            platform='Win32',
            webgl_vendor='Intel Inc.',
            renderer='Intel Iris OpenGL Engine',
            fix_hairline=True,
        )
        logger.info('Selenium stealth applied')

    # Suppress navigator.webdriver flag
    driver.execute_cdp_cmd(
        'Page.addScriptToEvaluateOnNewDocument',
        {'source': 'Object.defineProperty(navigator,"webdriver",'
                    '{get:()=>undefined})'},
    )

    logger.info(f'Chrome driver ready — download dir: {abs_dl}')
    return driver


# ─────────────────────────────────────────────────────────────────────────────
# Step helpers
# ─────────────────────────────────────────────────────────────────────────────

def _handle_cookies(driver):
    """Accept all cookies if the consent bar appears."""
    from selenium.webdriver.common.by import By
    from selenium.common.exceptions import TimeoutException

    logger.info('Handling cookie consent...')
    try:
        _wait_and_click(
            driver, By.CSS_SELECTOR,
            config.SELECTORS['cookie_accept'],
            timeout=10,
            description='Accept all cookies',
        )
        _human_delay(1.0, 2.0)
        logger.info('Cookie consent accepted')
    except TimeoutException:
        logger.info('No cookie consent bar — continuing')
    except Exception as e:
        logger.warning(f'Cookie handling error (non-fatal): {e}')


def _open_customisation_modal(driver):
    """
    Click the edit (pencil) icon next to any dimension to open the
    full customisation modal.  We target the one beside
    "Geopolitical entity (reporting)".
    """
    from selenium.webdriver.common.by import By

    logger.info('Opening customisation modal...')

    # Find all edit buttons (pencil icons)
    edit_buttons = driver.find_elements(
        By.CSS_SELECTOR, config.SELECTORS['edit_button']
    )
    logger.debug(f'Found {len(edit_buttons)} edit buttons')

    # Click the first one that is visible (usually next to geo or time)
    for btn in edit_buttons:
        try:
            if btn.is_displayed():
                driver.execute_script(
                    'arguments[0].scrollIntoView({block:"center"});', btn
                )
                _human_delay()
                btn.click()
                logger.info('Customisation modal opened')
                _human_delay(1.5, 2.5)
                return
        except Exception:
            continue

    raise RuntimeError('Could not open customisation modal')


def _click_dimension_tab(driver, code_text):
    """
    Inside the customisation modal, click the tab identified by its
    dimension code text, e.g. '[geo]', '[time]', '[na_item]', '[freq]', '[ppp_cat]'.
    """
    from selenium.webdriver.common.by import By

    logger.info(f'Switching to dimension tab: {code_text}')

    # Find all toggle buttons in the modal
    toggles = driver.find_elements(
        By.CSS_SELECTOR, 'mat-button-toggle'
    )

    for toggle in toggles:
        try:
            code_spans = toggle.find_elements(
                By.CSS_SELECTOR, config.SELECTORS['dimension_code']
            )
            for span in code_spans:
                if span.text.strip() == code_text:
                    btn = toggle.find_element(By.CSS_SELECTOR, 'button')
                    driver.execute_script(
                        'arguments[0].scrollIntoView({block:"center"});', btn
                    )
                    _human_delay()
                    btn.click()
                    _human_delay(0.8, 1.5)
                    logger.info(f'Clicked tab {code_text}')
                    return
        except Exception:
            continue

    raise RuntimeError(f'Dimension tab {code_text} not found')


def _click_select_all(driver):
    """Click the 'Select all' button in the current dimension panel."""
    from selenium.webdriver.common.by import By

    logger.info('Clicking "Select all"...')
    buttons = driver.find_elements(By.CSS_SELECTOR, 'button.ecl-button--secondary')
    for btn in buttons:
        try:
            label_spans = btn.find_elements(By.CSS_SELECTOR, 'span.ecl-button__label')
            for span in label_spans:
                if span.text.strip() == 'Select all':
                    driver.execute_script(
                        'arguments[0].scrollIntoView({block:"center"});', btn
                    )
                    _human_delay()
                    btn.click()
                    _human_delay(0.8, 1.5)
                    logger.info('"Select all" clicked')
                    return
        except Exception:
            continue

    # Already all selected — the button shows "All selected" (primary variant)
    logger.info('"Select all" not found — may already be all selected')


def _click_unselect_all(driver):
    """Click the 'Unselect all' button in the current dimension panel."""
    from selenium.webdriver.common.by import By

    logger.info('Clicking "Unselect all"...')
    buttons = driver.find_elements(By.CSS_SELECTOR, 'button.ecl-button--secondary')
    for btn in buttons:
        try:
            label_spans = btn.find_elements(By.CSS_SELECTOR, 'span.ecl-button__label')
            for span in label_spans:
                if span.text.strip() == 'Unselect all':
                    driver.execute_script(
                        'arguments[0].scrollIntoView({block:"center"});', btn
                    )
                    _human_delay()
                    btn.click()
                    _human_delay(0.8, 1.5)
                    logger.info('"Unselect all" clicked')
                    return
        except Exception:
            continue

    logger.warning('"Unselect all" button not found')


def _select_list_item_by_code(driver, code):
    """
    In the current selection list, find and select the item with the
    given data-scroll-id (e.g. 'PLI_EU27_2020', 'GDP').
    """
    from selenium.webdriver.common.by import By

    logger.info(f'Selecting list item: [{code}]')

    # Use data-scroll-id attribute for precise targeting
    selector = f'mat-list-option[data-scroll-id="{code}"]'
    items = driver.find_elements(By.CSS_SELECTOR, selector)

    if not items:
        raise RuntimeError(f'List item [{code}] not found')

    item = items[0]
    driver.execute_script(
        'arguments[0].scrollIntoView({block:"center"});', item
    )
    _human_delay()

    # Check if already selected
    is_selected = item.get_attribute('aria-selected') == 'true'
    if not is_selected:
        item.click()
        _human_delay(0.5, 1.0)
        logger.info(f'Selected [{code}]')
    else:
        logger.info(f'[{code}] already selected')


def _click_save_and_go(driver):
    """Click 'Save and go to data view' to apply filters and reload data."""
    from selenium.webdriver.common.by import By

    logger.info('Clicking "Save and go to data view"...')

    # Find buttons with the text "Save and go to data view"
    buttons = driver.find_elements(
        By.CSS_SELECTOR, 'button.ecl-button--primary.ecl-modal__button'
    )
    for btn in buttons:
        try:
            text = btn.text.strip()
            if 'Save and go to data view' in text:
                driver.execute_script(
                    'arguments[0].scrollIntoView({block:"center"});', btn
                )
                _human_delay()
                btn.click()
                logger.info('"Save and go to data view" clicked')
                _human_delay(3.0, 5.0)
                return
        except Exception:
            continue

    # Fallback: find div with that text inside the button
    buttons = driver.find_elements(
        By.CSS_SELECTOR, 'button.ecl-button--primary'
    )
    for btn in buttons:
        try:
            divs = btn.find_elements(By.TAG_NAME, 'div')
            for div in divs:
                if 'Save and go to data view' in div.text:
                    driver.execute_script(
                        'arguments[0].scrollIntoView({block:"center"});', btn
                    )
                    _human_delay()
                    btn.click()
                    logger.info('"Save and go to data view" clicked (via div)')
                    _human_delay(3.0, 5.0)
                    return
        except Exception:
            continue

    raise RuntimeError('"Save and go to data view" button not found')


def _wait_for_data_table(driver):
    """Wait for the ag-grid data table to fully load."""
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC

    logger.info('Waiting for data table to load...')
    wait = WebDriverWait(driver, config.WAIT_TIMEOUT)

    # Wait for the AG grid root
    wait.until(EC.presence_of_element_located(
        (By.CSS_SELECTOR, config.SELECTORS['ag_grid'])
    ))

    # Wait for data rows to appear
    wait.until(EC.presence_of_element_located(
        (By.CSS_SELECTOR, '.ag-row')
    ))

    _human_delay(2.0, 3.0)
    logger.info('Data table loaded')


def _trigger_download(driver):
    """
    Click the download toolbar icon, configure the download modal
    (format=xlsx, scope=pageViewData, add summary sheet), then confirm.
    """
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait, Select
    from selenium.webdriver.support import expected_conditions as EC

    logger.info('Triggering download...')

    # 1. Click the download toolbar button
    _wait_and_click(
        driver, By.CSS_SELECTOR,
        config.SELECTORS['download_toolbar_btn'],
        description='Download toolbar button',
    )
    _human_delay(1.5, 2.5)

    # 2. Wait for the download modal to open
    wait = WebDriverWait(driver, config.WAIT_TIMEOUT)
    wait.until(EC.presence_of_element_located(
        (By.CSS_SELECTOR, 'dialog.ecl-modal[open]')
    ))
    logger.info('Download modal opened')
    _human_delay(0.5, 1.0)

    # 3. Set file format to Spreadsheet (.xlsx)
    fmt_select = driver.find_element(
        By.CSS_SELECTOR, config.SELECTORS['download_format_select']
    )
    Select(fmt_select).select_by_value(config.DOWNLOAD_FORMAT)
    logger.info(f'Format set to: {config.DOWNLOAD_FORMAT}')
    _human_delay()

    # 4. Set data scope to "Only displayed dimensions"
    scope_select = driver.find_element(
        By.CSS_SELECTOR, config.SELECTORS['download_scope_select']
    )
    Select(scope_select).select_by_value(config.DOWNLOAD_SCOPE)
    logger.info(f'Scope set to: {config.DOWNLOAD_SCOPE}')
    _human_delay()

    # 5. Check "Add summary as a separate sheet" if configured
    if config.ADD_SUMMARY_SHEET:
        checkbox = driver.find_element(
            By.CSS_SELECTOR, config.SELECTORS['download_summary_checkbox']
        )
        if not checkbox.is_selected():
            # Click the label instead of the hidden checkbox
            label = driver.find_element(
                By.CSS_SELECTOR, f'label[for="{checkbox.get_attribute("id")}"]'
            )
            label.click()
            _human_delay()
            logger.info('Summary sheet checkbox checked')
        else:
            logger.info('Summary sheet checkbox already checked')

    # 6. Click the Download confirm button inside the modal
    footer_buttons = driver.find_elements(
        By.CSS_SELECTOR, config.SELECTORS['download_confirm_btn']
    )
    for btn in footer_buttons:
        try:
            spans = btn.find_elements(By.CSS_SELECTOR, 'span.ecl-button__label')
            for span in spans:
                if span.text.strip() == 'Download':
                    driver.execute_script(
                        'arguments[0].scrollIntoView({block:"center"});', btn
                    )
                    _human_delay()
                    btn.click()
                    logger.info('Download confirmed')
                    return
        except Exception:
            continue

    raise RuntimeError('Download confirm button not found')


def _wait_for_downloaded_file(download_dir, timeout=None):
    """
    Poll the download directory until an .xlsx file appears
    (and no .crdownload / .tmp partial files remain).
    Returns the path to the downloaded file.
    """
    timeout = timeout or config.DOWNLOAD_WAIT_TIME
    abs_dir = os.path.abspath(download_dir)
    logger.info(f'Waiting for download in: {abs_dir} (timeout={timeout}s)')

    start = time.time()
    while time.time() - start < timeout:
        # Check for partial downloads
        partials = (
            glob.glob(os.path.join(abs_dir, '*.crdownload'))
            + glob.glob(os.path.join(abs_dir, '*.tmp'))
        )
        xlsx_files = glob.glob(os.path.join(abs_dir, '*.xlsx'))

        if xlsx_files and not partials:
            # Pick the most recently modified xlsx
            xlsx_files.sort(key=os.path.getmtime, reverse=True)
            result = xlsx_files[0]
            file_size = os.path.getsize(result)
            logger.info(
                f'Download complete: {os.path.basename(result)} '
                f'({file_size:,} bytes)'
            )
            return result

        time.sleep(2)

    raise RuntimeError(
        f'Download timed out after {timeout}s — '
        f'no .xlsx file found in {abs_dir}'
    )


# ─────────────────────────────────────────────────────────────────────────────
# Public API
# ─────────────────────────────────────────────────────────────────────────────

def download():
    """
    Full Eurostat scraping workflow.
    Returns the local path to the downloaded .xlsx file.
    """
    download_dir = config.DOWNLOAD_RUN_DIR
    os.makedirs(download_dir, exist_ok=True)

    driver = None
    try:
        driver = _build_driver(download_dir)

        # Navigate
        logger.info(f'Navigating to: {config.BASE_URL}')
        driver.get(config.BASE_URL)
        time.sleep(config.PAGE_LOAD_DELAY)
        logger.info('Page loaded')

        # Cookies
        _handle_cookies(driver)

        # Open customisation modal
        _open_customisation_modal(driver)

        # ── GEO tab: select all countries ────────────────────────────────
        _click_dimension_tab(driver, '[geo]')
        _click_select_all(driver)

        # ── TIME tab: select all years ───────────────────────────────────
        _click_dimension_tab(driver, '[time]')
        _click_select_all(driver)

        # ── FREQ tab: ensure Annual is selected ──────────────────────────
        _click_dimension_tab(driver, '[freq]')
        # Annual [A] should be the only option and already selected
        _select_list_item_by_code(driver, 'A')

        # ── NA_ITEM tab: unselect all, then select PLI_EU27_2020 ─────────
        _click_dimension_tab(driver, '[na_item]')
        _click_unselect_all(driver)
        _human_delay(0.5, 1.0)
        _select_list_item_by_code(driver, 'PLI_EU27_2020')

        # ── PPP_CAT tab: unselect all, then select GDP ──────────────────
        _click_dimension_tab(driver, '[ppp_cat]')
        _click_unselect_all(driver)
        _human_delay(0.5, 1.0)
        _select_list_item_by_code(driver, 'GDP')

        # ── Apply filters ────────────────────────────────────────────────
        _click_save_and_go(driver)

        # Wait for data table
        _wait_for_data_table(driver)

        # Trigger download
        _trigger_download(driver)

        # Wait for file
        file_path = _wait_for_downloaded_file(download_dir)

        return file_path

    finally:
        if driver:
            driver.quit()
            logger.info('Browser closed')
