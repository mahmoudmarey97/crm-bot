"""
CRM Report Bot for crm.nerhadou.com

Reads exported-style Excel columns and creates PM reports automatically.

Run:
    pip install -r requirements.txt
    python bot.py

Important:
- Login is manual by default. The bot opens Chrome and waits until you login.
- Excel file must be named: reports.xlsx
- Each row = one report. Up to 4 products are supported.
"""

from __future__ import annotations

import logging
import re
import sys
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Optional

import pandas as pd
from selenium import webdriver
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver import ChromeOptions
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.remote.webdriver import WebDriver
from selenium.webdriver.remote.webelement import WebElement
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait


# =========================
# SETTINGS
# =========================

BASE_URL = "https://crm.nerhadou.com"
EXCEL_FILE = "reports.xlsx"
OUTPUT_FILE = "reports_result.xlsx"

# Change only if CRM date field expects another format.
# Screenshot looks like 05/05/2026, so this default is month/day/year.
CRM_DATE_FORMAT = "%m/%d/%Y"

WAIT_SECONDS = 20
PRODUCT_LIMIT = 4

# Use a phone-like browser size because your CRM UI is mobile/responsive.
WINDOW_SIZE = (430, 950)

# Manual login is safest. Bot opens browser, you login, then press Enter in CMD.
MANUAL_LOGIN = True

# Optional automatic login. Leave empty if using manual login.
CRM_EMAIL = ""
CRM_PASSWORD = ""


# =========================
# LOGGING
# =========================

logging.basicConfig(
    filename="logs.txt",
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    encoding="utf-8",
)
console = logging.StreamHandler(sys.stdout)
console.setLevel(logging.INFO)
console.setFormatter(logging.Formatter("%(message)s"))
logging.getLogger().addHandler(console)


# =========================
# HELPERS
# =========================

def clean(value: Any) -> str:
    """Return a safe stripped string from Excel cell."""
    if pd.isna(value):
        return ""
    text = str(value).strip()
    if text.lower() in {"nan", "none", "null"}:
        return ""
    return text


def normalize(value: str) -> str:
    """Normalize CRM/export values for matching visible UI text."""
    text = clean(value)
    text = text.replace("_", " ")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def format_date(value: Any) -> str:
    """Convert Excel date to CRM date string."""
    if pd.isna(value) or clean(value) == "":
        return ""
    if isinstance(value, datetime):
        return value.strftime(CRM_DATE_FORMAT)

    # pandas Timestamp / Excel serial / text
    try:
        dt = pd.to_datetime(value, errors="raise")
        return dt.strftime(CRM_DATE_FORMAT)
    except Exception:
        return clean(value)


def wait(driver: WebDriver, seconds: int = WAIT_SECONDS) -> WebDriverWait:
    return WebDriverWait(driver, seconds)


def js_click(driver: WebDriver, element: WebElement) -> None:
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", element)
    time.sleep(0.2)
    driver.execute_script("arguments[0].click();", element)


def visible_text_xpath(text: str) -> str:
    safe = text.replace("'", "\\'")
    return f"//*[contains(normalize-space(translate(., '_', ' ')), '{safe}')]"


def click_by_text(driver: WebDriver, text: str, timeout: int = WAIT_SECONDS) -> None:
    text = normalize(text)
    xpath = (
        f"//*[self::a or self::button or self::div or self::span or self::li]"
        f"[contains(normalize-space(translate(., '_', ' ')), \"{text}\")]"
    )
    el = wait(driver, timeout).until(EC.element_to_be_clickable((By.XPATH, xpath)))
    js_click(driver, el)


def current_url_contains(driver: WebDriver, fragment: str) -> bool:
    return fragment.lower() in driver.current_url.lower()


# =========================
# CRM FORM FUNCTIONS
# =========================

def open_reports_page(driver: WebDriver) -> None:
    driver.get(f"{BASE_URL}/reports")
    time.sleep(2)
    if "login" in driver.current_url.lower() or "auth" in driver.current_url.lower():
        raise RuntimeError("Not logged in. Login first, then run again or use manual login.")


def open_add_pm_visit(driver: WebDriver) -> None:
    open_reports_page(driver)
    click_by_text(driver, "Add New PM Visit")
    time.sleep(2)


def click_dropdown_near_label(driver: WebDriver, label: str, occurrence: int = 1) -> None:
    """
    Click dropdown/input/select belonging to label.
    occurrence is useful for repeated product fields:
    Name #1, Message #1, Name #2, etc.
    """
    label_norm = normalize(label)
    label_xpath = (
        f"(//*[contains(normalize-space(translate(., '_', ' ')), \"{label_norm}\")])"
        f"[{occurrence}]"
    )
    label_el = wait(driver).until(EC.presence_of_element_located((By.XPATH, label_xpath)))
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", label_el)
    time.sleep(0.2)

    # Try fields after the label.
    candidates_xpath = (
        f"({label_xpath}/following::select | "
        f"{label_xpath}/following::input | "
        f"{label_xpath}/following::textarea | "
        f"{label_xpath}/following::*[contains(@class,'select') or contains(@class,'dropdown') or @role='combobox'])[1]"
    )
    candidates = driver.find_elements(By.XPATH, candidates_xpath)
    if candidates:
        js_click(driver, candidates[0])
        return

    # Fallback: click label itself.
    js_click(driver, label_el)


def click_dropdown_by_placeholder_or_text(driver: WebDriver, text: str) -> None:
    norm = normalize(text)
    xpath = (
        f"//*[contains(@placeholder, \"{norm}\") or "
        f"contains(normalize-space(translate(., '_', ' ')), \"{norm}\")]"
    )
    el = wait(driver).until(EC.element_to_be_clickable((By.XPATH, xpath)))
    js_click(driver, el)


def select_modal_option(driver: WebDriver, option_text: str, timeout: int = WAIT_SECONDS) -> None:
    """
    Select option from the radio-list modal.
    Supports long lists by scrolling the active modal.
    """
    target = normalize(option_text)
    if not target:
        return

    end_time = time.time() + timeout
    last_scroll_top = -1

    while time.time() < end_time:
        option_xpath = (
            f"//*[self::label or self::div or self::span or self::li]"
            f"[normalize-space(translate(., '_', ' ')) = \"{target}\" "
            f"or contains(normalize-space(translate(., '_', ' ')), \"{target}\")]"
        )
        options = [el for el in driver.find_elements(By.XPATH, option_xpath) if el.is_displayed()]
        if options:
            js_click(driver, options[0])
            time.sleep(0.7)
            return

        # Scroll likely modal/list container, not whole page only.
        driver.execute_script(
            """
            const candidates = [...document.querySelectorAll('div, ul, section')].filter(e => {
              const s = getComputedStyle(e);
              return e.scrollHeight > e.clientHeight && ['auto','scroll'].includes(s.overflowY);
            });
            const el = candidates.sort((a,b)=>b.clientHeight-a.clientHeight)[0] || document.scrollingElement;
            el.scrollTop += 450;
            return el.scrollTop;
            """
        )
        time.sleep(0.4)

        # Also PageDown in case modal listens to keyboard scroll.
        try:
            driver.switch_to.active_element.send_keys(Keys.PAGE_DOWN)
        except Exception:
            pass

    raise TimeoutException(f"Option not found in modal/list: {target}")


def select_customer(driver: WebDriver, customer: str) -> None:
    click_dropdown_by_placeholder_or_text(driver, "Select customer")
    select_modal_option(driver, customer)


def select_visit_type(driver: WebDriver, visit_type: str) -> None:
    click_dropdown_near_label(driver, "Visit Type", 1)
    select_modal_option(driver, normalize(visit_type).title())


def fill_date(driver: WebDriver, value: Any) -> None:
    date_text = format_date(value)
    if not date_text:
        return

    # Try any visible date input first, then first text input near Date.
    inputs = driver.find_elements(By.XPATH, "//input[not(@type='hidden')]")
    if not inputs:
        click_dropdown_near_label(driver, "Date", 1)
        inputs = driver.find_elements(By.XPATH, "//input[not(@type='hidden')]")

    # Prefer input close to Date label.
    date_inputs = driver.find_elements(
        By.XPATH,
        "(//*[contains(normalize-space(.),'Date')]/following::input[not(@type='hidden')])[1]"
    )
    target = date_inputs[0] if date_inputs else inputs[0]

    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", target)
    target.click()
    target.send_keys(Keys.CONTROL, "a")
    target.send_keys(date_text)
    time.sleep(0.3)


def fill_comment(driver: WebDriver, comment: str) -> None:
    if not clean(comment):
        return
    textareas = driver.find_elements(By.XPATH, "//textarea")
    if not textareas:
        return
    area = textareas[-1]
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", area)
    area.click()
    area.send_keys(Keys.CONTROL, "a")
    area.send_keys(clean(comment))


@dataclass
class ProductData:
    name: str = ""
    ladder: str = ""
    action: str = ""
    competitor: str = ""
    message: str = ""


def add_product_if_needed(driver: WebDriver, product_index: int) -> None:
    if product_index == 1:
        # Some pages show first product fields only after clicking add product.
        name_fields = driver.find_elements(By.XPATH, "//*[contains(normalize-space(.),'Name')]")
        if name_fields:
            return
    click_by_text(driver, "add product")
    time.sleep(1)


def fill_product(driver: WebDriver, product: ProductData, product_index: int) -> None:
    if not product.name:
        return

    add_product_if_needed(driver, product_index)

    # For repeated fields, each product block repeats labels.
    occurrence = product_index

    click_dropdown_near_label(driver, "Name", occurrence)
    select_modal_option(driver, product.name)

    if product.message:
        click_dropdown_near_label(driver, "Message", occurrence)
        select_modal_option(driver, product.message)

    if product.ladder:
        # CRM label typo in export: lader/adaption, UI: Ladder of Adoption.
        click_dropdown_near_label(driver, "Lader of Adoption", occurrence)
        select_modal_option(driver, product.ladder)

    if product.action:
        click_dropdown_near_label(driver, "Action", occurrence)
        select_modal_option(driver, product.action)

    if product.competitor:
        click_dropdown_near_label(driver, "Competitor", occurrence)
        select_modal_option(driver, product.competitor)


def save_report(driver: WebDriver) -> None:
    click_by_text(driver, "save")
    time.sleep(2)


def read_product(row: pd.Series, index: int) -> ProductData:
    return ProductData(
        name=normalize(row.get(f"Product {index}", "")),
        ladder=normalize(row.get(f"Product {index} lader of adaption", "")),
        action=normalize(row.get(f"Product {index} action", "")),
        competitor=normalize(row.get(f"Product {index} competitor", "")),
        message=normalize(row.get(f"Product {index} message", "")),
    )


def create_report(driver: WebDriver, row: pd.Series) -> None:
    open_add_pm_visit(driver)

    select_customer(driver, row["Customer"])
    fill_date(driver, row["Date"])
    select_visit_type(driver, row["Visit Type"])

    for product_index in range(1, PRODUCT_LIMIT + 1):
        product = read_product(row, product_index)
        if product.name:
            fill_product(driver, product, product_index)

    fill_comment(driver, row.get("Comment", ""))
    save_report(driver)


# =========================
# BROWSER + MAIN
# =========================

def build_driver() -> WebDriver:
    options = ChromeOptions()
    options.add_argument(f"--window-size={WINDOW_SIZE[0]},{WINDOW_SIZE[1]}")
    options.add_argument("--disable-notifications")
    options.add_argument("--start-maximized")
    options.add_experimental_option("excludeSwitches", ["enable-logging"])
    return webdriver.Chrome(options=options)


def login(driver: WebDriver) -> None:
    driver.get(BASE_URL)
    time.sleep(2)

    if MANUAL_LOGIN:
        logging.info("Chrome opened. Login to CRM manually, then come back to CMD and press Enter.")
        input("Press Enter after successful login...")
        return

    if not CRM_EMAIL or not CRM_PASSWORD:
        raise RuntimeError("CRM_EMAIL / CRM_PASSWORD are empty. Use MANUAL_LOGIN=True or fill credentials.")

    email_fields = driver.find_elements(By.XPATH, "//input[@type='email' or @name='email' or contains(@placeholder,'mail')]")
    password_fields = driver.find_elements(By.XPATH, "//input[@type='password' or @name='password']")
    if not email_fields or not password_fields:
        raise RuntimeError("Login fields not found. Use manual login.")

    email_fields[0].send_keys(CRM_EMAIL)
    password_fields[0].send_keys(CRM_PASSWORD)
    click_by_text(driver, "login", timeout=5)
    time.sleep(5)


def validate_columns(df: pd.DataFrame) -> None:
    required = ["Date", "Visit Type", "Customer", "Comment"]
    for i in range(1, PRODUCT_LIMIT + 1):
        required += [
            f"Product {i}",
            f"Product {i} lader of adaption",
            f"Product {i} action",
            f"Product {i} competitor",
            f"Product {i} message",
        ]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError("Missing columns in Excel: " + ", ".join(missing))


def main() -> None:
    excel_path = Path(EXCEL_FILE)
    if not excel_path.exists():
        raise FileNotFoundError(f"Put your Excel file beside bot.py and rename it to: {EXCEL_FILE}")

    df = pd.read_excel(excel_path)
    validate_columns(df)

    if "Bot Status" not in df.columns:
        df["Bot Status"] = ""
    if "Bot Error" not in df.columns:
        df["Bot Error"] = ""

    driver = build_driver()
    try:
        login(driver)

        for idx, row in df.iterrows():
            status = clean(row.get("Bot Status", ""))
            if status.upper() == "DONE":
                logging.info(f"Row {idx + 2}: skipped, already DONE")
                continue

            customer = clean(row.get("Customer", ""))
            if not customer:
                df.at[idx, "Bot Status"] = "SKIPPED"
                df.at[idx, "Bot Error"] = "Empty Customer"
                continue

            try:
                logging.info(f"Row {idx + 2}: creating report for {customer}")
                create_report(driver, row)
                df.at[idx, "Bot Status"] = "DONE"
                df.at[idx, "Bot Error"] = ""
                logging.info(f"Row {idx + 2}: DONE")
            except Exception as exc:
                err = str(exc)[:500]
                df.at[idx, "Bot Status"] = "ERROR"
                df.at[idx, "Bot Error"] = err
                logging.exception(f"Row {idx + 2}: ERROR | {err}")

            # Save progress after every row.
            df.to_excel(OUTPUT_FILE, index=False)

    finally:
        df.to_excel(OUTPUT_FILE, index=False)
        logging.info(f"Saved result file: {OUTPUT_FILE}")
        try:
            driver.quit()
        except WebDriverException:
            pass


if __name__ == "__main__":
    main()
