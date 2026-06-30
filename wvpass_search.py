"""
WV PASS Court Records - Name Search + Excel Export
Uses Selenium for browser automation + win32com for Outlook email reading.

Requirements:
    pip install selenium openpyxl pywin32
    Download ChromeDriver matching your Chrome version from https://chromedriver.chromium.org/
    Place chromedriver.exe in the same folder as this script or on your PATH.

Usage:
    python wvpass_search.py
"""

import os
import re
import time
import datetime
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.common.exceptions import TimeoutException, NoSuchElementException
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

# ─── CONFIG ───────────────────────────────────────────────────────────────────
EMAIL    = ""
PASSWORD = ""
HEADLESS = False

SEARCH_NAMES = [
    "JG Wentworth",
    "J.G. Wentworth",
    "J G Wentworth",
    "J. G. Wentworth",
    "JG Wentworth Organizations",
    "J.G. Wentworth Organizations",
    "JG Wentworth Organizations, LLC",
    "J.G. Wentworth Organizations, LLC",
    "J G Wentworth Organizations, LLC",
    "J. G. Wentworth Organizations, LLC",
    "JG Wentworth Organizations LLC",
    "J.G. Wentworth Organizations LLC",
    "J G Wentworth Organizations LLC",
    "J. G. Wentworth Organizations LLC",
    "JG Wentworth Originations",
    "J.G. Wentworth Originations",
    "JG Wentworth Originations, LLC",
    "J.G. Wentworth Originations, LLC",
    "J G Wentworth Originations, LLC",
    "J. G. Wentworth Originations, LLC",
    "JG Wentworth Originations LLC",
    "J.G. Wentworth Originations LLC",
    "J G Wentworth Originations LLC",
    "J. G. Wentworth Originations LLC",
    "Peachtree Settlement Funding, LLC",
    "Peachtree Settlement Funding LLC",
    "Peachtree Settlement Funding",
    "Peach tree Settlement Funding, LLC",
    "Peach tree Settlement Funding LLC",
    "Peach tree Settlement Funding",
    "DRB Capital LLC",
    "DRB Capital, LLC",
    "Stone Street Capital LLC",
    "Stone Street Capital, LLC",
    "AA Ron I LLC",
    "AA Ron I, LLC",
    "Abactor LLC",
    "Abactor, LLC",
    "Abidole LLC",
    "Abidole, LLC",
    "Adenna Med LLC",
    "Adenna Med, LLC",
    "Adventura LLC",
    "Adventura, LLC",
    "AGPI LLC",
    "AGPI, LLC",
    "Aikman Structured Finance LLC",
    "Aikman Structured Finance, LLC",
    "Annuity Transfers Ltd",
    "Apis Management LLC",
    "Apis Management, LLC",
    "Atlas Legal Funding III LP",
    "AXE Finance LLC",
    "AXE Finance, LLC",
    "B.A.W.21",
    "B.R. Wright LLC",
    "B.R. Wright, LLC",
    "BHG Structured Settlements Inc",
    "BHG Structured Settlements, Inc",
    "Bifco, LLC",
    "Blue Grape LLC",
    "Blue Grape, LLC",
    "Catalina Structured Funding Inc",
    "Catalina Structured Funding, Inc",
    "Concordis Group Limited",
    "Conrad Factoring, LLC",
    "Conrad Factoring LLC",
    "Cornerstone Funding LLC",
    "Cornerstone Funding, LLC",
    "Fast Annuity Settlement Transfers LLC",
    "Fast Annuity Settlement Transfers, LLC",
    "FL Assignments Corp",
    "G.D.T.R.F.B. LLC",
    "G.D.T.R.F.B., LLC",
    "G7 Crescenta LLC",
    "G7 Crescenta, LLC",
    "Genex Capital Corp",
    "GJ 123 LLC",
    "GJ 123, LLC",
    "Greenwood Funding LLC",
    "Greenwood Funding, LLC",
    "Grier I LLC",
    "Grier I, LLC",
    "Hakstol Group LLC",
    "Hakstol Group, LLC",
    "Hiddenview Ent, LLC",
    "JLC Capital Funding, LLC",
    "KN Direct Capital LLC",
    "KN Direct Capital, LLC",
    "Lane Nimitz LLC",
    "Lane Nimitz, LLC",
    "Lasko LLC",
    "Lasko, LLC",
    "Leaf 002 LLC",
    "Leaf 002, LLC",
    "Legere LLC",
    "Legere, LLC",
    "Lottery Funding, LLC",
    "M McDougall LLC",
    "M McDougall, LLC",
    "Majestic Funding LLC",
    "Majestic Funding, LLC",
    "Mic-Bry8",
    "Olive Branch Funding LLC",
    "Olive Branch Funding, LLC",
    "Palermo Group LLC",
    "Palermo Group, LLC",
    "Palm Green Closing, LLC",
    "Palm Harbor LLC",
    "Palm Harbor, LLC",
    "Passira Mal LLC",
    "Passira Mal, LLC",
    "Patriot Settlement Resources LLC",
    "Patriot Settlement Resources, LLC",
    "QLS Funding LLC",
    "QLS Funding, LLC",
    "Reliance Funding LLC",
    "Reliance Funding, LLC",
    "Rocorp Corporation",
    "RSL Funding LLC",
    "RSL Funding, LLC",
    "Savannah Settlements LLC",
    "Savannah Settlements, LLC",
    "Sempra Finance LLC",
    "Sempra Finance, LLC",
    "Seneca Originations",
    "SeneOne LLC",
    "SeneOne, LLC",
    "Settlement Capital Corp",
    "Settlement Status LLC",
    "Settlement Status, LLC",
    "Somerton LLC",
    "Somerton, LLC",
    "Stratcap Investments Inc.",
    "Stratcap Investments, Inc.",
    "Stratton Asset Funding LLC",
    "Stratton Asset Funding, LLC",
    "Structured Asset Funding",
    "TKD LLC",
    "TKD, LLC",
    "TRM V LLC",
    "TRM V, LLC",
    "Tybenz LLC",
    "Tybenz, LLC",
    "Uber Funding LLC",
    "Uber Funding, LLC",
    "Vintage Equity Group LLC",
    "Vintage Equity Group, LLC",
    "Wepaymore Funding",
    "Wepaymore Funding, LLC",
    "Zakho Way LLC",
    "Zakho Way, LLC",
    "GREAT PLAINS MANAGEMENT CORPORATION",
    "T ENE LLC",
    "T ENE, LLC",
    "RD FITZ LLC",
    "RD FITZ, LLC",
    "GA OFF LLC",
    "GA OFF, LLC",
    "Assured Management Corporation",
    "BENTZEN FINANCIAL LLC",
    "BENTZEN FINANCIAL, LLC",
]

EXCEL_PATH = r"C:\Users\SmaranUppal\OneDrive - CBC Settlement Funding\Documents\Automations\West Virginia\wvpass_results.xlsx"

TODAY         = datetime.date.today()
FROM_DATE     = TODAY - datetime.timedelta(days=60)
DATE_FROM_STR = FROM_DATE.strftime("%m/%d/%Y")
DATE_TO_STR   = TODAY.strftime("%m/%d/%Y")

COL_COUNTY       = 2
COL_CASE_NUMBER  = 3
COL_STYLE        = 5
COL_CREATED_DATE = 6

TARGET_SUBJECT     = "wvpass account email verification code"
INCORRECT_CODE_MSG = "That code is incorrect. Please try again."
# ──────────────────────────────────────────────────────────────────────────────


# ── Selenium helpers ──────────────────────────────────────────────────────────

def make_driver():
    opts = Options()
    if HEADLESS:
        opts.add_argument("--headless=new")
    opts.add_argument("--start-maximized")
    opts.add_argument("--disable-notifications")
    # Use chromedriver from PATH or same folder as script
    driver = webdriver.Chrome(options=opts)
    driver.implicitly_wait(5)
    return driver


def wait_for(driver, by, selector, timeout=15):
    return WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((by, selector))
    )


def wait_for_visible(driver, by, selector, timeout=15):
    return WebDriverWait(driver, timeout).until(
        EC.visibility_of_element_located((by, selector))
    )


def wait_for_clickable(driver, by, selector, timeout=15):
    return WebDriverWait(driver, timeout).until(
        EC.element_to_be_clickable((by, selector))
    )


def clear_and_type(element, text):
    element.clear()
    element.send_keys(text)


# ── Outlook helpers ───────────────────────────────────────────────────────────

def get_inbox():
    """Get Outlook inbox, reconnecting if the COM connection has dropped."""
    import win32com.client
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        inbox   = outlook.GetNamespace("MAPI").GetDefaultFolder(6)
        _ = inbox.Name  # test connection
        return inbox
    except Exception:
        import win32com.client as wc
        wc.pythoncom.CoUninitialize()
        wc.pythoncom.CoInitialize()
        outlook = wc.Dispatch("Outlook.Application")
        return outlook.GetNamespace("MAPI").GetDefaultFolder(6)


def get_all_matching_emails():
    """Returns {ts: body} for every email matching TARGET_SUBJECT."""
    inbox = get_inbox()
    found = {}
    for msg in list(inbox.Items):
        try:
            if (msg.Subject or "").lower().strip() == TARGET_SUBJECT:
                ts = int(msg.ReceivedTime.timestamp())
                found[ts] = msg.Body or ""
        except Exception:
            continue
    return found


def get_latest_ts_before_send():
    existing = get_all_matching_emails()
    print(f"[Outlook] Existing matching emails: {len(existing)}")
    for ts in sorted(existing.keys(), reverse=True):
        print(f"  ts={ts}  ({datetime.datetime.fromtimestamp(ts).strftime('%Y-%m-%d %H:%M:%S')} local)")
    return set(existing.keys())


def get_code_from_outlook(known_ts_set, timeout_seconds=120):
    print(f"[Outlook] Polling for a new email not in {len(known_ts_set)} known timestamps...")
    deadline = time.time() + timeout_seconds
    while time.time() < deadline:
        try:
            current = get_all_matching_emails()
            new_ts_list = [ts for ts in current if ts not in known_ts_set]
            if new_ts_list:
                newest_ts = max(new_ts_list)
                body = current[newest_ts]
                print(f"[Outlook] ✅ New email found! ts={newest_ts}  ({datetime.datetime.fromtimestamp(newest_ts).strftime('%Y-%m-%d %H:%M:%S')} local)")
                print(f"[Outlook] Body preview: {body[:200]}")
                match = re.search(r'Your code is[:\s]+(\d{6})', body, re.IGNORECASE)
                if not match:
                    match = re.search(r'\b(\d{6})\b', body)
                if match:
                    code = match.group(1)
                    print(f"[Outlook] ✅ Code extracted: {code}")
                    return code, newest_ts
                else:
                    print("[Outlook] ⚠️ New email found but no 6-digit code. Full body:")
                    print(body)
            else:
                print(f"[Outlook] No new email yet ({len(current)} known). Retrying in 5s...")
        except Exception as e:
            print(f"[Outlook] Connection error: {e} — retrying in 5s...")
        time.sleep(5)
    raise TimeoutError("[Outlook] No new verification email received within timeout.")


# ── Excel helpers ─────────────────────────────────────────────────────────────

def load_existing_case_numbers(excel_path):
    if not os.path.exists(excel_path):
        return set()
    wb = load_workbook(excel_path)
    ws = wb.active
    case_numbers = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[1]:
            case_numbers.add(str(row[1]).strip())
    return case_numbers


def append_to_excel(excel_path, new_rows):
    if os.path.exists(excel_path):
        wb = load_workbook(excel_path)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "WV PASS Results"
        headers = ["County", "Case Number", "Style", "Created Date"]
        for col, header in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font      = Font(bold=True, color="FFFFFF", name="Arial")
            cell.fill      = PatternFill("solid", start_color="1F4E79")
            cell.alignment = Alignment(horizontal="center")
        ws.column_dimensions["A"].width = 20
        ws.column_dimensions["B"].width = 25
        ws.column_dimensions["C"].width = 60
        ws.column_dimensions["D"].width = 15

    for row in new_rows:
        ws.append([row["County"], row["Case Number"], row["Style"], row["Created Date"]])
        last_row = ws.max_row
        for col in range(1, 5):
            cell = ws.cell(row=last_row, column=col)
            cell.font      = Font(name="Arial")
            cell.alignment = Alignment(horizontal="left")

    wb.save(excel_path)
    print(f"[Excel] Saved {len(new_rows)} new row(s) → {excel_path}")


# ── Main ──────────────────────────────────────────────────────────────────────

def run():
    driver = make_driver()
    wait   = WebDriverWait(driver, 20)

    try:
        # ── Login ─────────────────────────────────────────────────────────────
        print("[Browser] Navigating to WVPASS...")
        driver.get("https://wvpass.courtswva.com/")

        # Click Login button on homepage
        wait.until(EC.element_to_be_clickable((By.XPATH, "//button[contains(text(),'Login')] | //a[contains(text(),'Login')]"))).click()

        # Wait for Azure B2C login page
        wait.until(EC.presence_of_element_located((By.ID, "email")))
        print("[Browser] Entering credentials...")
        driver.find_element(By.ID, "email").send_keys(EMAIL)
        driver.find_element(By.ID, "password").send_keys(PASSWORD)
        driver.find_element(By.ID, "next").click()

        # Wait for verification page
        print("[Browser] Waiting for verification page...")
        wait.until(EC.element_to_be_clickable((By.ID, "ReadOnlyEmail_ver_but_send")))
        print("[Browser] ✅ Verification page loaded.")

        # Snapshot known emails BEFORE clicking send
        known_ts_set = get_latest_ts_before_send()
        print("[Browser] Clicking 'Send verification code'...")
        driver.find_element(By.ID, "ReadOnlyEmail_ver_but_send").click()

        # Poll for new email
        code, new_ts = get_code_from_outlook(known_ts_set=known_ts_set)
        print(f"[Browser] Entering code: {code}")
        code_input = wait.until(EC.visibility_of_element_located((By.ID, "ReadOnlyEmail_ver_input")))
        clear_and_type(code_input, code)
        driver.find_element(By.ID, "ReadOnlyEmail_ver_but_verify").click()
        time.sleep(2)

        # If rejected, wait for next email without resending
        if INCORRECT_CODE_MSG in driver.find_element(By.TAG_NAME, "body").text:
            print("[Browser] ⚠️ Code rejected. Waiting for next email without resending...")
            known_ts_set.add(new_ts)
            code, new_ts = get_code_from_outlook(known_ts_set=known_ts_set)
            print(f"[Browser] Entering new code: {code}")
            code_input = driver.find_element(By.ID, "ReadOnlyEmail_ver_input")
            clear_and_type(code_input, code)
            driver.find_element(By.ID, "ReadOnlyEmail_ver_but_verify").click()
            time.sleep(2)

        print("[Browser] ✅ Code accepted!")

        # Click Continue if present
        try:
            wait_for_clickable(driver, By.ID, "continue", timeout=10).click()
        except TimeoutException:
            pass

        # Wait for redirect back to WVPASS and handle "An error occurred" with retry
        print("[Browser] Waiting for redirect to WVPASS...")
        WebDriverWait(driver, 30).until(
            lambda d: "wvpass.courtswva.com" in d.current_url
        )
        time.sleep(3)

        # Handle "An error has occurred" page — click Retry if shown
        if "An error has occurred" in driver.find_element(By.TAG_NAME, "body").text:
            print("[Browser] ⚠️ Error page detected — clicking Retry...")
            driver.find_element(By.XPATH, "//button[contains(text(),'Retry')]").click()
            time.sleep(3)

        print(f"[Browser] ✅ Logged in! URL: {driver.current_url}")

        # ── Wait for app to fully settle after login ──────────────────────────
        print("[Browser] Waiting 10 seconds for app to fully load after login...")
        time.sleep(10)

        # ── Navigate to Name Search by clicking the sidebar link ────────────
        # We click the anchor tag instead of driver.get() because this is a
        # SPA — direct URL navigation triggers the error page but clicking
        # the link lets the router handle it correctly.
        print("[Browser] Clicking Name link in sidebar...")
        for attempt in range(1, 6):
            try:
                name_link = WebDriverWait(driver, 10).until(
                    EC.element_to_be_clickable(
                        (By.XPATH, '//a[@aria-label="Name" and contains(@href,"Search/Name")]')
                    )
                )
                name_link.click()
                # Wait for the name input to appear
                WebDriverWait(driver, 10).until(EC.visibility_of_element_located(
                    (By.XPATH, '//input[@placeholder="Enter name..."]')
                ))
                print("[Browser] ✅ Name Search page loaded.")
                break
            except Exception as e:
                print(f"[Browser] ⚠️ Attempt {attempt} failed: {e}")
                time.sleep(3)
                body_text = driver.find_element(By.TAG_NAME, "body").text
                if "An error has occurred" in body_text:
                    print("[Browser] Error page — clicking Retry...")
                    try:
                        driver.find_element(By.XPATH, "//button[contains(text(),'Retry')]").click()
                        time.sleep(5)
                    except Exception:
                        pass
        else:
            raise Exception("[Browser] Could not load Name Search page after 5 attempts.")

        existing_case_numbers = load_existing_case_numbers(EXCEL_PATH)
        print(f"[Excel] {len(existing_case_numbers)} existing case numbers loaded.")

        all_new_rows  = []
        seen_this_run = set()

        for name in SEARCH_NAMES:
            print(f"\n[Search] Searching for: '{name}'")

            # Fill Name
            name_input = wait.until(EC.visibility_of_element_located(
                (By.XPATH, '//input[@placeholder="Enter name..."]')
            ))
            name_input.clear()
            name_input.send_keys(name)

            # Fill Date From (first Select date... input)
            date_inputs = driver.find_elements(By.XPATH, '//input[@placeholder="Select date..."]')
            date_inputs[0].clear()
            date_inputs[0].send_keys(DATE_FROM_STR)

            # Fill Date To (second Select date... input)
            date_inputs[1].clear()
            date_inputs[1].send_keys(DATE_TO_STR)

            # Click the form Search button (not the nav sidebar one)
            search_btns = driver.find_elements(By.XPATH, '//button[normalize-space(text())="Search"]')
            # The form Search button has class "btn btn-primary btn-md", nav one has "sidenav-button"
            form_search = next(
                b for b in search_btns if "sidenav-button" not in b.get_attribute("class")
            )
            form_search.click()
            time.sleep(3)

            # Extract results from tbody
            try:
                rows = driver.find_elements(By.XPATH, "//tbody/tr")
            except Exception:
                rows = []
            print(f"[Search] Found {len(rows)} result row(s).")

            name_new = 0
            for row in rows:
                cells = row.find_elements(By.TAG_NAME, "td")
                if len(cells) < 7:
                    continue

                county       = cells[COL_COUNTY].text.strip()
                case_number  = cells[COL_CASE_NUMBER].text.strip()
                style        = cells[COL_STYLE].text.strip()
                created_date = cells[COL_CREATED_DATE].text.strip()

                if not case_number:
                    continue
                if case_number in seen_this_run:
                    print(f"  [Skip] Duplicate within run: {case_number}")
                    continue
                if case_number in existing_case_numbers:
                    print(f"  [Skip] Already in Excel: {case_number}")
                    continue

                seen_this_run.add(case_number)
                all_new_rows.append({
                    "County":       county,
                    "Case Number":  case_number,
                    "Style":        style,
                    "Created Date": created_date,
                })
                print(f"  [New]  {case_number} | {county} | {style[:50]}")
                name_new += 1

            print(f"[Search] '{name}' → {name_new} new result(s).")

        if all_new_rows:
            append_to_excel(EXCEL_PATH, all_new_rows)
            print(f"\n✅ Done! {len(all_new_rows)} new row(s) appended to Excel.")
        else:
            print("\n✅ Done! No new results to add.")

    finally:
        print("[Browser] Closing browser...")
        driver.quit()


if __name__ == "__main__":
    run()