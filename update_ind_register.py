"""
Refreshes "IND recognized sponsors.xlsx" from the live IND public registers
(work + research) via Selenium, syncs both register sheets, and appends one
row to the "Update History" sheet per run.

Structured as an ETL pipeline:
  Extract   — scrape the live IND registers; read the existing xlsx sheets
  Transform — diff existing vs. live rows (added / removed / renamed)
  Load      — write the synced rows back, append history, backup, save

Works even if "IND recognized sponsors.xlsx" does not exist yet — a fresh
workbook with the three expected sheets is created on first run.

Usage:
    python update_ind_register.py
"""
import datetime
import re
import shutil
import sys
import time
from pathlib import Path

import openpyxl
from selenium import webdriver
from selenium.webdriver.chrome.options import Options

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")

REPO_ROOT = Path(__file__).parent
XLSX_PATH = REPO_ROOT / "IND recognized sponsors.xlsx"
BACKUP_DIR = REPO_ROOT / "backups"

REGISTERS = [
    {
        "sheet": "Public register work",
        "url": "https://ind.nl/nl/openbaar-register-erkende-referenten/openbaar-register-arbeid",
        "has_no_column": True,
    },
    {
        "sheet": "Public register research",
        "url": "https://ind.nl/nl/openbaar-register-erkende-referenten/openbaar-register-onderzoek",
        "has_no_column": False,
    },
]

HISTORY_SHEET = "Update History"
HISTORY_HEADERS = ["My update Timestamp", "IND last update", "#public register work", "#public register research"]

DUTCH_MONTHS = {
    "januari": 1, "februari": 2, "maart": 3, "april": 4, "mei": 5, "juni": 6,
    "juli": 7, "augustus": 8, "september": 9, "oktober": 10, "november": 11, "december": 12,
}

TABLE_JS = """
const table = document.querySelector('table');
if (!table) return null;
const rows = table.querySelectorAll('tr');
const out = [];
rows.forEach(r => {
    const cells = r.querySelectorAll('td, th');
    const vals = Array.from(cells).map(c => c.innerText.trim());
    if (vals.length) out.push(vals);
});
return out;
"""


# ============================================================================
# EXTRACT
# ============================================================================

def extract_live_register(url):
    """Scrape one IND register page via headless Selenium/Chrome.

    Returns (rows, ind_last_update_date) where rows is a list of
    (name, kvk_str) in the site's own display order."""
    opts = Options()
    opts.add_argument("--headless=new")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    driver = webdriver.Chrome(options=opts)
    driver.set_page_load_timeout(60)
    try:
        driver.get(url)
        time.sleep(5)
        data = driver.execute_script(TABLE_JS)
        if not data:
            raise RuntimeError(f"No table found at {url}")
        ind_date = _parse_ind_last_update(driver.page_source)

        rows = []
        for r in data[1:]:  # skip header row
            if len(r) < 2:
                continue
            name, kvk = r[0].strip(), r[1].strip()
            if not kvk.isdigit():
                continue
            rows.append((name, kvk))
        return rows, ind_date
    finally:
        driver.quit()


def _parse_ind_last_update(html):
    m = re.search(r"bijgewerkt op (\d{1,2}) (\w+) (\d{4})", html)
    if not m:
        return None
    day, month_name, year = m.groups()
    month = DUTCH_MONTHS.get(month_name.lower())
    if month is None:
        return None
    return datetime.date(int(year), month, int(day))


def extract_sheet_rows(ws, has_no_column):
    """Read the current data rows out of a register sheet.
    Returns a list of (name, int(kvk)) in file order."""
    name_col = 2 if has_no_column else 1
    kvk_col = 3 if has_no_column else 2
    rows = []
    row = 2
    while True:
        name = ws.cell(row=row, column=name_col).value
        kvk = ws.cell(row=row, column=kvk_col).value
        if name is None and kvk is None:
            break
        if kvk is not None:
            rows.append((str(name).strip() if name else "", int(kvk)))
        row += 1
    return rows


# ============================================================================
# TRANSFORM
# ============================================================================

def diff_registers(existing_rows, fresh_rows):
    """Compare existing sheet rows against freshly scraped rows.

    KvK is NOT guaranteed unique in this register (e.g. a ministry and a
    subordinate agency can share one KvK as separate rows) — diffing on the
    full (name, kvk) pair, rather than kvk alone, means no physical row is
    ever silently collapsed or dropped.

    Returns a dict: before, after, added, removed, renamed.
    """
    fresh_pairs_list = [(name, int(kvk)) for name, kvk in fresh_rows]

    existing_pairs = set(existing_rows)
    fresh_pairs = set(fresh_pairs_list)

    added_pairs = fresh_pairs - existing_pairs
    removed_pairs = existing_pairs - fresh_pairs

    # Rename detection only where unambiguous: exactly one name on each side
    # for that KvK, so we're not guessing across a shared-KvK multi-name case.
    existing_names_by_kvk = {}
    for name, kvk in existing_rows:
        existing_names_by_kvk.setdefault(kvk, []).append(name)
    fresh_names_by_kvk = {}
    for name, kvk in fresh_pairs_list:
        fresh_names_by_kvk.setdefault(kvk, []).append(name)

    renamed = []
    for kvk, old_names in existing_names_by_kvk.items():
        new_names = fresh_names_by_kvk.get(kvk, [])
        if len(old_names) == 1 and len(new_names) == 1 and old_names[0] != new_names[0]:
            old_pair, new_pair = (old_names[0], kvk), (new_names[0], kvk)
            if old_pair in removed_pairs and new_pair in added_pairs:
                renamed.append((old_names[0], new_names[0], kvk))
                removed_pairs.discard(old_pair)
                added_pairs.discard(new_pair)

    return {
        "before": len(existing_rows),
        "after": len(fresh_rows),
        "added": list(added_pairs),
        "removed": list(removed_pairs),
        "renamed": renamed,
    }


# ============================================================================
# LOAD
# ============================================================================

def ensure_workbook():
    """Load the xlsx if it exists; otherwise bootstrap a fresh workbook with
    the three expected sheets and headers. Returns (workbook, is_new)."""
    if XLSX_PATH.exists():
        return openpyxl.load_workbook(XLSX_PATH), False

    print(f"No existing '{XLSX_PATH.name}' found — creating a new workbook.")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for reg in REGISTERS:
        ws = wb.create_sheet(reg["sheet"])
        headers = ["No", "Organisation", "KvK number"] if reg["has_no_column"] else ["Organisation", "KvK number"]
        ws.append(headers)
    history_ws = wb.create_sheet(HISTORY_SHEET)
    history_ws.append(HISTORY_HEADERS)
    return wb, True


def backup_xlsx():
    """Copy the current xlsx into backups/ before it gets overwritten.
    No-op (returns None) when there's nothing to back up yet."""
    if not XLSX_PATH.exists():
        return None
    BACKUP_DIR.mkdir(exist_ok=True)
    stamp = datetime.datetime.now().strftime("%Y-%m-%d_%H%M%S")
    dest = BACKUP_DIR / f"IND recognized sponsors_{stamp}.xlsx"
    shutil.copy2(XLSX_PATH, dest)
    return dest


def load_sheet_rows(ws, has_no_column, fresh_rows, existing_count):
    """Write fresh_rows into ws starting at row 2, clearing any leftover
    rows if the register shrank since the last run."""
    name_col = 2 if has_no_column else 1
    kvk_col = 3 if has_no_column else 2

    r = 2
    for idx, (name, kvk) in enumerate(fresh_rows, start=1):
        if has_no_column:
            ws.cell(row=r, column=1, value=idx)
        ws.cell(row=r, column=name_col, value=name)
        ws.cell(row=r, column=kvk_col, value=int(kvk))
        r += 1

    old_end_row = 2 + existing_count
    if r < old_end_row:
        last_col = ws.max_column
        for clear_row in range(r, old_end_row):
            for c in range(1, last_col + 1):
                ws.cell(row=clear_row, column=c, value=None)


def load_history_row(wb, my_timestamp, ind_last_update, work_count, research_count):
    ws = wb[HISTORY_SHEET]
    next_row = ws.max_row + 1
    ws.cell(row=next_row, column=1, value=my_timestamp)
    ws.cell(row=next_row, column=2, value=ind_last_update)
    ws.cell(row=next_row, column=3, value=work_count)
    ws.cell(row=next_row, column=4, value=research_count)
    # match existing date formatting used in row 2
    ws.cell(row=next_row, column=1).number_format = "mm/dd/yy"
    ws.cell(row=next_row, column=2).number_format = "mm/dd/yy"


# ============================================================================
# ORCHESTRATION
# ============================================================================

def _print_diff(diff):
    print(f"  Before: {diff['before']}  After: {diff['after']}  "
          f"Added: {len(diff['added'])}  Removed: {len(diff['removed'])}  Renamed: {len(diff['renamed'])}")
    if diff["added"]:
        names = ", ".join(n for n, _ in diff["added"][:10])
        print(f"    + {names}" + (" ..." if len(diff["added"]) > 10 else ""))
    if diff["removed"]:
        names = ", ".join(n for n, _ in diff["removed"][:10])
        print(f"    - {names}" + (" ..." if len(diff["removed"]) > 10 else ""))
    if diff["renamed"]:
        for old, new, kvk in diff["renamed"][:10]:
            print(f"    ~ [{kvk}] {old!r} -> {new!r}")
        if len(diff["renamed"]) > 10:
            print("    ...")


def main():
    # LOAD (setup) — open the target workbook, bootstrapping it if this is the
    # very first run, and snapshot the pre-run file before anything is overwritten.
    wb, is_new = ensure_workbook()
    if not is_new:
        backup_path = backup_xlsx()
        print(f"Backed up existing file to: {backup_path.relative_to(REPO_ROOT)}")
    print()

    counts = {}
    ind_dates = {}

    for reg in REGISTERS:
        # EXTRACT — pull the current live table + the sheet's existing rows.
        print(f"Scraping {reg['sheet']} ...")
        fresh_rows, ind_date = extract_live_register(reg["url"])
        print(f"  {len(fresh_rows)} rows fetched from live register  |  IND last update: {ind_date}")

        ws = wb[reg["sheet"]]
        existing_rows = extract_sheet_rows(ws, reg["has_no_column"])

        # TRANSFORM — diff the two row sets (pure function, no workbook writes).
        diff = diff_registers(existing_rows, fresh_rows)

        # LOAD — write the synced rows back into the sheet.
        load_sheet_rows(ws, reg["has_no_column"], fresh_rows, diff["before"])

        counts[reg["sheet"]] = diff["after"]
        ind_dates[reg["sheet"]] = ind_date
        _print_diff(diff)
        print()

    # TRANSFORM — fold the per-register results into the single row that
    # the Update History sheet expects (one row covers both registers).
    work_count = counts.get("Public register work", 0)
    research_count = counts.get("Public register research", 0)
    work_ind_date = ind_dates.get("Public register work")
    research_ind_date = ind_dates.get("Public register research")

    if work_ind_date and research_ind_date and work_ind_date != research_ind_date:
        print(f"WARNING: work register says last updated {work_ind_date}, "
              f"research register says {research_ind_date} — using work's date for the history row.")

    ind_last_update = work_ind_date or research_ind_date
    my_timestamp = datetime.date.today()

    # LOAD (finalize) — append the run's history row and persist everything to disk.
    load_history_row(wb, my_timestamp, ind_last_update, work_count, research_count)
    wb.save(XLSX_PATH)

    print(f"Saved: {XLSX_PATH.name}")
    print(f"Update History: appended row — My update: {my_timestamp}  |  IND last update: {ind_last_update}  "
          f"|  work: {work_count}  |  research: {research_count}")


if __name__ == "__main__":
    main()
