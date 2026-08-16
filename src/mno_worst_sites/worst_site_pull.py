"""Downloads the monthly "Worst Sites" incident export from the MNO NetOps
Portal (Common Query) and saves it into data/input/.

Logs in with NETOPS_USERNAME / NETOPS_PASSWORD env vars, applies the saved
query template, sets the Created At range to the current calendar month
(1st 00:00:00 through the last day 23:59:59), runs the query, submits an
export, then finds the matching task in the Order Export Log by Task ID (so
a concurrent export by another user is never downloaded by mistake) and
downloads it once it succeeds.
"""
import os
import subprocess
import sys
import time
from datetime import date, datetime, timedelta
from pathlib import Path

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import NoSuchElementException, StaleElementReferenceException

URL = "https://portal.example-mno-netops.com/portal-web/portal/homepage.html#%2FOrderQuery%2FOrderQuery%2FCommonQuery"
TEMPLATE_NAME = "Worst Sites"
ELEMENT_TIMEOUT = 20

# repo root: src/mno_worst_sites/worst_site_pull.py -> parents[2] when run
# from source; when frozen (e.g. PyInstaller), fall back to the exe's own
# folder since the source tree no longer exists at runtime.
if getattr(sys, "frozen", False):
    PROJECT_ROOT = Path(sys.executable).resolve().parent
else:
    PROJECT_ROOT = Path(__file__).resolve().parents[2]
RAW_WORKBOOK_DIR = PROJECT_ROOT / "data" / "input"
DEBUG_DIR = PROJECT_ROOT / "data" / "debug"


def wait_for_clickable(driver, by, value, timeout=ELEMENT_TIMEOUT):
    """Wait for an element to actually be present and clickable, instead of
    guessing a fixed sleep is long enough — this is what export_submit was
    missing when the page took longer than 3s to render its dialog."""
    return WebDriverWait(driver, timeout).until(EC.element_to_be_clickable((by, value)))


def click_when_stable(driver, by, value, timeout=ELEMENT_TIMEOUT, retries=5):
    """Locate + click, retrying on StaleElementReferenceException.

    For live-filter-as-you-type dropdowns (e.g. the template selector): each
    keystroke re-queries and re-renders the list, so an element located once
    can be replaced before the click lands. Waiting longer doesn't help —
    the element just needs to be relocated and clicked again."""
    last_exc = None
    for _ in range(retries):
        try:
            wait_for_clickable(driver, by, value, timeout).click()
            return
        except StaleElementReferenceException as exc:
            last_exc = exc
            time.sleep(0.5)
    raise last_exc


def dump_failure_state(driver, label):
    """On any failure, save a screenshot + page source so the next failure
    is diagnosable instead of a guess — there is no human watching this run."""
    DEBUG_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base = DEBUG_DIR / f"{stamp}_{label}"
    try:
        driver.save_screenshot(f"{base}.png")
        with open(f"{base}.html", "w", encoding="utf-8") as f:
            f.write(driver.page_source)
        print(f"Failure state saved -> {base}.png / {base}.html")
    except Exception as exc:
        print(f"Could not save failure state: {exc}")


def get_target_date_range() -> tuple[date, date]:
    """Beginning of the current calendar month through its last day."""
    start = date.today().replace(day=1)
    next_month = (start + timedelta(days=32)).replace(day=1)
    end = next_month - timedelta(days=1)
    return start, end


def wait_for_text(driver, min_length=200, attempts=30, interval=4):
    """Poll for body text, tolerating a body that doesn't exist yet.

    Right after switching into a freshly-opened tab/iframe (e.g. the "New
    Tab" that exportResult opens), the document can briefly have no <body>
    at all (still navigating from about:blank) — find_element raises
    NoSuchElementException in that window, which must be swallowed here or
    it aborts the whole retry loop on the very first check instead of
    waiting for the frame to finish loading."""
    for _ in range(attempts):
        try:
            if len(driver.find_element(By.TAG_NAME, "body").text) > min_length:
                return
        except NoSuchElementException:
            pass
        time.sleep(interval)
    raise TimeoutError("Page content never rendered")


def wait_for_iframe(driver, src_fragment, attempts=20, interval=2):
    for _ in range(attempts):
        frames = [
            f for f in driver.find_elements(By.TAG_NAME, "iframe")
            if src_fragment in (f.get_attribute("src") or "")
        ]
        if frames:
            return frames[0]
        time.sleep(interval)
    raise TimeoutError(f"iframe containing '{src_fragment}' never appeared")


def switch_to_iframe(driver, src_fragment, attempts=20, interval=2):
    """Find the iframe and switch to it in one step, retrying on stale element."""
    for _ in range(attempts):
        try:
            frames = [
                f for f in driver.find_elements(By.TAG_NAME, "iframe")
                if src_fragment in (f.get_attribute("src") or "")
            ]
            if frames:
                driver.switch_to.frame(frames[0])
                return
        except StaleElementReferenceException:
            pass
        time.sleep(interval)
    raise TimeoutError(f"iframe containing '{src_fragment}' never appeared")


def js_click(driver, element):
    driver.execute_script("arguments[0].scrollIntoView(true); arguments[0].click();", element)


def login(driver, username, password):
    driver.get(URL)
    wait_for_clickable(driver, By.ID, "username").send_keys(username)
    driver.find_element(By.ID, "password").send_keys(password)
    driver.find_element(By.ID, "loginButton").click()
    time.sleep(8)
    driver.get(URL)
    # No wait_for_text() here: the substantial post-login content (the
    # CommonQuery ticket grid) renders inside a nested iframe, not the
    # top-level body — checking body.text at this point can never exceed
    # the threshold no matter how long you wait, even on a fully successful
    # load (confirmed via a failure screenshot showing the page completely
    # rendered with real data while this check was still timing out). The
    # caller's wait_for_iframe(driver, "CommonQuery") right after login()
    # returns is the correctly-scoped check for "has the page loaded".


def select_template(driver, name):
    template_input = wait_for_clickable(driver, By.CSS_SELECTOR, "#template input.el-input__inner")
    template_input.click()
    time.sleep(1)
    template_input.send_keys(name)
    time.sleep(1)  # let the live-filter search settle before the first lookup
    click_when_stable(driver, By.CSS_SELECTOR, f"li.el-select-dropdown__item[title='{name}']")
    time.sleep(1)


def set_date_range(driver, start_date: date, end_date: date):
    driver.find_element(By.ID, "advanced_query").click()

    start_str = start_date.strftime("%Y-%m-%d 00:00:00")
    end_str = end_date.strftime("%Y-%m-%d 23:59:59")

    start_input = wait_for_clickable(driver, By.ID, "createTimeStart")
    start_input.click()
    time.sleep(1)
    start_input.clear()
    start_input.send_keys(start_str)
    time.sleep(1)

    end_input = driver.find_element(By.ID, "createTimeEnd")
    end_input.click()
    time.sleep(1)
    end_input.clear()
    end_input.send_keys(end_str)
    time.sleep(1)

    # blur the end field so the typed value commits
    driver.find_element(By.XPATH, "//div[contains(@class,'label') and text()='Created At']").click()
    time.sleep(1)

    assert start_input.get_attribute("value") == start_str, "start date did not commit"
    assert end_input.get_attribute("value") == end_str, "end date did not commit"


def run_query(driver):
    driver.find_element(By.ID, "search").click()
    time.sleep(5)


def submit_export(driver):
    js_click(driver, wait_for_clickable(driver, By.ID, "export"))
    export_submit = wait_for_clickable(driver, By.ID, "export_submit")
    export_submit.click()
    warning_ok = wait_for_clickable(
        driver, By.XPATH, "//div[contains(@class,'prompt-btns')]//button[span[text()='OK']]"
    )
    warning_ok.click()
    time.sleep(1)


def get_latest_task_id(driver):
    rows = driver.find_elements(By.CSS_SELECTOR, "tr.el-table__row")
    if not rows:
        raise RuntimeError("No rows in Order Export Log")
    first_row = rows[0]
    task_id_cell = first_row.find_element(By.CSS_SELECTOR, ".column_taskId .cell span")
    return task_id_cell.text.strip()


def filter_by_task_id(driver, task_id):
    filter_input = driver.find_element(By.CSS_SELECTOR, "input[placeholder='Enter the task ID.']")
    filter_input.click()
    filter_input.clear()
    filter_input.send_keys(task_id)
    driver.find_element(By.ID, "search").click()
    time.sleep(3)


def wait_for_succeed_and_download(driver, timeout_seconds=600, poll_interval=10):
    deadline = time.time() + timeout_seconds
    while time.time() < deadline:
        rows = driver.find_elements(By.CSS_SELECTOR, "tr.el-table__row")
        if rows:
            status = rows[0].find_element(By.CSS_SELECTOR, ".column_taskStatus .cell").text.strip()
            print(f"Export task status: {status}")
            if status == "Succeed":
                rows[0].find_element(By.ID, "download").click()
                return
            if status.lower() == "failed":
                raise RuntimeError("Export task failed")
        time.sleep(poll_interval)
        driver.find_element(By.ID, "search").click()
    raise TimeoutError("Export task did not succeed within timeout")


def wait_for_download(directory: Path, before: set, timeout_seconds=120):
    """
    Wait for the actual export (.xlsx) to land, ignoring any other browser
    download artifact. The portal has been observed to also drop an unrelated
    'downloads.htm' alongside the real export; an earlier version of this
    function required *every* new file to finish (no .crdownload left at
    all), which meant a stray, never-completing 'downloads.htm.crdownload'
    blocked detection forever even after the real .xlsx had fully landed —
    a confirmed false-timeout bug. Scoping to .xlsx specifically avoids that.
    """
    deadline = time.time() + timeout_seconds
    while time.time() < deadline:
        current = set(os.listdir(directory))
        new_files = current - before
        finished = {f for f in new_files if f.lower().endswith(".xlsx")}
        if finished:
            return finished
        time.sleep(2)
    raise TimeoutError("Download did not complete within timeout")


def main():
    username = os.environ["NETOPS_USERNAME"]
    password = os.environ["NETOPS_PASSWORD"]
    start_date, end_date = get_target_date_range()
    print(f"Target date range (Created At): {start_date} to {end_date}")

    RAW_WORKBOOK_DIR.mkdir(parents=True, exist_ok=True)
    files_before = set(os.listdir(RAW_WORKBOOK_DIR))

    # Always run Chrome headlessly; scheduled runs should not open a browser window.
    options = Options()
    options.add_argument("--headless=new")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-software-rasterizer")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--no-sandbox")
    options.add_experimental_option("prefs", {
        "download.default_directory": str(RAW_WORKBOOK_DIR.resolve()),
        "download.prompt_for_download": False,
        "safebrowsing.enabled": True,
    })
    service = Service()
    if hasattr(subprocess, "CREATE_NO_WINDOW"):
        service.creation_flags = subprocess.CREATE_NO_WINDOW
    driver = webdriver.Chrome(service=service, options=options)
    # Headless Chrome blocks file downloads unless explicitly allowed via CDP.
    driver.execute_cdp_cmd("Page.setDownloadBehavior", {
        "behavior": "allow",
        "downloadPath": str(RAW_WORKBOOK_DIR.resolve()),
    })

    try:
        login(driver, username, password)

        switch_to_iframe(driver, "CommonQuery")
        wait_for_text(driver)

        select_template(driver, TEMPLATE_NAME)
        set_date_range(driver, start_date, end_date)
        run_query(driver)
        submit_export(driver)

        js_click(driver, wait_for_clickable(driver, By.ID, "exportResult"))

        driver.switch_to.default_content()
        switch_to_iframe(driver, "OrderExportLogs")
        wait_for_text(driver)

        task_id = get_latest_task_id(driver)
        print(f"Our export task ID: {task_id}")
        filter_by_task_id(driver, task_id)

        wait_for_succeed_and_download(driver)
        new_files = wait_for_download(RAW_WORKBOOK_DIR, files_before)
        print(f"Downloaded into data/input/: {sorted(new_files)}")

        # The portal has been observed to drop an unrelated 'downloads.htm'
        # (and its .crdownload) alongside the real export — clean those up
        # so they don't accumulate run after run; they don't match *.xlsx
        # so they're harmless to the pipeline, just clutter.
        for stray in (set(os.listdir(RAW_WORKBOOK_DIR)) - files_before) - new_files:
            try:
                os.remove(RAW_WORKBOOK_DIR / stray)
                print(f"Removed unrelated download artifact: {stray}")
            except OSError as exc:
                print(f"Could not remove unrelated artifact {stray}: {exc}")
    except Exception:
        dump_failure_state(driver, "failure")
        raise
    finally:
        driver.quit()


if __name__ == "__main__":
    main()
