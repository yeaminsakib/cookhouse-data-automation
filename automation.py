"""
automation.py
Playwright automation for Employee Food Transaction form.

Real field IDs found from browser inspection:
  Add button       : #addbutton
  Employee Name    : #EmpId           (ui-autocomplete input)
  Food Item        : #FoodItemCostId  (select)
  Item Quantity    : #ItemQuantity
  Check Date       : #CheckDate       (text input with date picker)
  Save button      : input[type='submit'].btn-info
"""

import json
import logging
import time
from pathlib import Path
from typing import Callable, Optional

import pandas as pd
from playwright.sync_api import (
    BrowserContext,
    Page,
    Playwright,
    TimeoutError as PlaywrightTimeoutError,
    sync_playwright,
)

logger = logging.getLogger(__name__)

DEFAULT_CONFIG_PATH = Path(__file__).parent / "config.json"
BROWSER_PROFILE_DIR = Path(__file__).parent / "browser_profile"
FAILED_ENTRIES_PATH = Path(__file__).parent / "failed_entries.xlsx"


# ---------------------------------------------------------------------------
# Time -> Meal name mapping
# Matches the exact dropdown options on the website:
#   Breakfast, Lunch, Dinner, Sehri, Evening Snacks, Morning Tea, Ifter, etc.
# ---------------------------------------------------------------------------

def time_to_meal(time_str: str) -> str:
    """
    Convert a time string (HH:MM or HH:MM:SS) to the matching
    Food Item dropdown label on the website.

    Ranges (adjust here if the company schedule changes):
      00:00 - 06:59  -> Sehri        (pre-dawn meal)
      07:00 - 08:59  -> Breakfast
      09:00 - 10:59  -> Breakfast
      11:00 - 11:59  -> 
      12:00 - 14:59  -> Lunch
      15:00 - 16:59  -> Evening Snacks
      17:00 - 20:59  -> Dinner
      21:00 - 21:59  -> Ifter
      22:00 - 23:59  -> Dinner
    """
    from datetime import datetime as _dt
    s = str(time_str).strip()
    hour = None
    for fmt in ("%H:%M:%S", "%H:%M", "%I:%M %p", "%I:%M%p"):
        try:
            hour = _dt.strptime(s, fmt).hour
            break
        except ValueError:
            pass
    if hour is None:
        try:
            hour = int(s.split(":")[0])
        except Exception:
            return "Breakfast"   # safe default

    #if 0  <= hour <= 6:   return "Sehri"
    #if 7  <= hour <= 8:   return "Morning Tea"
    if 7  <= hour <= 10:  return "Breakfast"
    #if hour == 11:        return "Noon Tea"
    if 12 <= hour <= 17:  return "Lunch"
    #if 15 <= hour <= 16:  return "Evening Snacks"
    if 18 <= hour <= 24:  return "Dinner"
    #if hour == 21:        return "Ifter"
    return "Dinner"


# ---------------------------------------------------------------------------
# Config loader
# ---------------------------------------------------------------------------

def load_config(config_path: str = str(DEFAULT_CONFIG_PATH)) -> dict:
    with open(config_path, "r", encoding="utf-8") as f:
        config = json.load(f)
    logger.info(f"Config loaded from: {config_path}")
    return config


# ---------------------------------------------------------------------------
# Login helpers
# ---------------------------------------------------------------------------

def is_logged_in(page: Page, config: dict) -> bool:
    try:
        page.goto(config["target_url"], wait_until="domcontentloaded",
                  timeout=config["timeouts"].get("page_load", 30000))
        if page.url.rstrip("/") == config["login_url"].rstrip("/"):
            logger.info("Redirected to login — session expired.")
            return False
        success_sel = config.get("selectors", {}).get(
            "login_success_indicator", "nav, header")
        page.wait_for_selector(success_sel, timeout=5000)
        logger.info("Session valid.")
        return True
    except Exception:
        logger.info("Session check failed — will login.")
        return False


def perform_login(page: Page, config: dict) -> None:
    sel     = config.get("selectors", {})
    timeout = config["timeouts"].get("page_load", 30000)

    page.goto(config["login_url"], wait_until="domcontentloaded", timeout=timeout)
    logger.info("Logging in...")

    page.locator(sel.get("login_username_field", "#UserNumber")).fill(config["username"])
    page.locator(sel.get("login_password_field", "#Password")).fill(config["password"])
    page.locator(sel.get("login_submit_button", "button[type='submit']")).click()

    try:
        page.wait_for_url(
            lambda url: url.rstrip("/") != config["login_url"].rstrip("/"),
            timeout=timeout)
        logger.info("Login successful.")
    except PlaywrightTimeoutError:
        try:
            page.wait_for_selector(
                sel.get("login_success_indicator", "nav, header"), timeout=5000)
            logger.info("Login confirmed via indicator.")
        except PlaywrightTimeoutError as e:
            raise RuntimeError(
                "Login failed. Check username/password and login selectors in config.json."
            ) from e


# ---------------------------------------------------------------------------
# Core automation
# ---------------------------------------------------------------------------

class FoodEntryAutomation:
    """
    Automates Employee Food Transaction form using real field IDs.
    Per-row flow:
      1. Click #addbutton
      2. Type name into #EmpId → wait for jQuery UI autocomplete → select by UserID
      3. Select #FoodItemCostId  (Food Item dropdown)
      4. Fill #ItemQuantity
      5. Fill #CheckDate  (injected via JS for reliable date picker interaction)
      6. Click save  input[type='submit'].btn-info
      7. Wait for success indicator
    """

    def __init__(self, config: dict,
                 progress_callback: Optional[Callable[[int, int], None]] = None,
                 log_callback: Optional[Callable[[str], None]] = None,
                 stop_flag=None):
        self.config   = config
        self.sel      = config.get("selectors", {})
        self.timeouts = config.get("timeouts", {})
        self.progress_callback = progress_callback
        self.log_callback      = log_callback
        self.stop_flag         = stop_flag
        self.success_count     = 0
        self.failed_rows: list = []

    def _log(self, msg: str) -> None:
        logger.info(msg)
        if self.log_callback:
            self.log_callback(msg)

    def _should_stop(self) -> bool:
        return self.stop_flag is not None and self.stop_flag.is_set()

    # ── Step 1: Click Add button ────────────────────────────────────────

    def _click_add(self, page: Page) -> None:
        """Click #addbutton to open the new-record form."""
        try:
            btn = page.locator("#addbutton")
            btn.wait_for(state="visible",
                         timeout=self.timeouts.get("page_load", 30000))
            btn.click()
            self._log("  Clicked [Add] button.")
            page.wait_for_timeout(700)
        except PlaywrightTimeoutError:
            raise RuntimeError(
                "Add button (#addbutton) not found. "
                "Make sure you are on the correct target_url page."
            )

    # ── Step 2: Employee Name autocomplete ──────────────────────────────

    def _fill_employee(self, page: Page, name: str, user_id: str) -> bool:
        """
        Type name into #EmpId, wait for jQuery UI autocomplete (.ui-autocomplete),
        then click the item whose text contains the UserID.
        """
        drop_timeout = self.timeouts.get("dropdown_wait", 6000)

        emp_input = page.locator("#EmpId")
        emp_input.wait_for(state="visible",
                            timeout=self.timeouts.get("page_load", 30000))
        emp_input.click()
        emp_input.fill("")
        emp_input.type(name, delay=80)
        self._log(f"  Typed employee name: '{name}'")

        # Wait for jQuery UI autocomplete list
        try:
            page.wait_for_selector(
                "ul.ui-autocomplete", state="visible", timeout=drop_timeout)
        except PlaywrightTimeoutError:
            self._log(f"  Autocomplete did not appear for '{name}'.")
            return False

        items = page.locator("ul.ui-autocomplete li.ui-menu-item")
        count = items.count()
        self._log(f"  Autocomplete: {count} suggestion(s). Looking for UserID '{user_id}'...")

        # Match by UserID in item text
        for i in range(count):
            item = items.nth(i)
            try:
                text = item.inner_text().strip()
                if str(user_id).strip() in text:
                    item.click()
                    self._log(f"  Selected: '{text}'")
                    page.wait_for_timeout(400)
                    return True
            except Exception:
                pass

        # Fallback: check data attributes
        for i in range(count):
            item = items.nth(i)
            for attr in ["data-id", "data-value", "data-empid", "value"]:
                try:
                    val = item.get_attribute(attr) or ""
                    if str(user_id).strip() == val.strip():
                        item.click()
                        self._log(f"  Selected via {attr}='{user_id}'")
                        page.wait_for_timeout(400)
                        return True
                except Exception:
                    pass

        # Last resort: pick first item if only one result
        if count == 1:
            text = items.nth(0).inner_text().strip()
            items.nth(0).click()
            self._log(f"  Only one suggestion — selected: '{text}'")
            page.wait_for_timeout(400)
            return True

        self._log(f"  UserID '{user_id}' not found in autocomplete for '{name}'.")
        return False

    # ── Step 3: Food Item select ────────────────────────────────────────

    def _select_food_item(self, page: Page, food_item: str) -> bool:
        """Select #FoodItemCostId by label or value."""
        sel_el = page.locator("#FoodItemCostId")
        try:
            sel_el.wait_for(state="visible",
                             timeout=self.timeouts.get("page_load", 30000))
        except PlaywrightTimeoutError:
            self._log("  #FoodItemCostId not found.")
            return False

        # Try exact label match
        try:
            sel_el.select_option(label=food_item)
            self._log(f"  Food Item selected: '{food_item}'")
            return True
        except Exception:
            pass

        # Try exact value match
        try:
            sel_el.select_option(value=food_item)
            self._log(f"  Food Item selected by value: '{food_item}'")
            return True
        except Exception:
            pass

        # Partial case-insensitive match
        options = sel_el.locator("option").all()
        for opt in options:
            label = opt.inner_text().strip()
            value = opt.get_attribute("value") or ""
            if food_item.lower() in label.lower() or food_item.lower() in value.lower():
                sel_el.select_option(label=label)
                self._log(f"  Food Item partial match: '{label}'")
                return True

        available = [o.inner_text().strip() for o in options]
        self._log(f"  Food Item '{food_item}' not found. Available: {available}")
        return False

    # ── Step 4: Item Quantity ───────────────────────────────────────────

    def _fill_quantity(self, page: Page, quantity: str) -> None:
        qty = page.locator("#ItemQuantity")
        qty.wait_for(state="visible", timeout=8000)
        qty.click()
        qty.fill("")
        qty.fill(str(quantity).strip())
        self._log(f"  Quantity filled: '{quantity}'")

    # ── Step 5: Check Date ──────────────────────────────────────────────

    def _fill_date(self, page: Page, check_date: str) -> None:
        """
        #CheckDate is a text input with a custom date picker (picker__input class).
        Most reliable approach: set value via JavaScript + fire change event,
        then also try direct fill as fallback.
        """
        date_str = str(check_date).strip()

        # Try JS injection first (bypasses custom picker widget)
        try:
            page.evaluate("""(args) => {
                const el = document.getElementById('CheckDate');
                if (el) {
                    el.value = args.val;
                    el.dispatchEvent(new Event('input',  {bubbles: true}));
                    el.dispatchEvent(new Event('change', {bubbles: true}));
                }
            }""", {"val": date_str})
            self._log(f"  CheckDate set via JS: '{date_str}'")
        except Exception as e:
            self._log(f"  JS date injection failed: {e}")

        # Also fill hidden submit field if present
        try:
            page.evaluate("""(args) => {
                const el = document.querySelector('[name="CheckDate_submit"]');
                if (el) {
                    el.value = args.val;
                    el.dispatchEvent(new Event('change', {bubbles: true}));
                }
            }""", {"val": date_str})
        except Exception:
            pass

        # Verify the value was set
        try:
            val = page.locator("#CheckDate").input_value()
            if val != date_str:
                # Direct fill fallback
                page.locator("#CheckDate").triple_click()
                page.locator("#CheckDate").fill(date_str)
                self._log(f"  CheckDate fallback fill: '{date_str}'")
        except Exception:
            pass

    # ── Step 6: Save ───────────────────────────────────────────────────

    def _click_save(self, page: Page, name: str) -> bool:
        """Click the submit button and wait for success."""
        save_sel    = "input[type='submit'].btn-info"
        success_sel = self.sel.get(
            "success_indicator",
            ".alert-success, .alert.alert-success, .toast-success")
        submit_timeout = self.timeouts.get("submit_wait", 12000)
        after_save     = self.timeouts.get("after_save", 2000)

        page.locator(save_sel).click()
        self._log("  Clicked [Save] — waiting for confirmation...")

        # Wait for success alert
        try:
            page.wait_for_selector(
                success_sel, state="visible", timeout=submit_timeout)
            self._log(f"  Save confirmed for '{name}'.")
            page.wait_for_timeout(after_save)
            return True
        except PlaywrightTimeoutError:
            pass

        # Fallback: if Add button is visible again, form was submitted successfully
        try:
            page.locator("#addbutton").wait_for(state="visible", timeout=4000)
            self._log(f"  Form closed after Save — treating as success.")
            return True
        except PlaywrightTimeoutError:
            pass

        # Fallback: if URL changed or page reloaded, treat as success
        try:
            page.wait_for_load_state("networkidle", timeout=4000)
            if page.locator("#addbutton").is_visible():
                self._log(f"  Page reloaded, Add button visible — success.")
                return True
        except Exception:
            pass

        self._log(f"  No success confirmation found for '{name}'.")
        return False

    # ── Full row pipeline ───────────────────────────────────────────────

    def _submit_row(self, page: Page, row: dict) -> bool:
        name       = str(row["Name"]).strip()
        user_id    = str(row["UserID"]).strip()
        time_val   = str(row["Time"]).strip()
        check_date = str(row.get("CheckDate", "")).strip()

        self._log(f"  Name='{name}' | UserID='{user_id}' | "
                  f"Time='{time_val}' | Date='{check_date}'")

        page.goto(self.config["target_url"], wait_until="domcontentloaded",
                  timeout=self.timeouts.get("page_load", 30000))
        try:
            page.wait_for_load_state(
                "networkidle", timeout=self.timeouts.get("page_load", 30000))
        except PlaywrightTimeoutError:
            pass

        # 1. Click Add
        self._click_add(page)

        # 2. Employee name + autocomplete
        if not self._fill_employee(page, name, user_id):
            self._log(f"  Could not find UserID '{user_id}' for '{name}'.")
            return False

        # 3. Food Item — auto-map Time to meal name
        meal_name = time_to_meal(time_val)
        self._log(f"  Time '{time_val}' -> Meal: '{meal_name}'")
        if not self._select_food_item(page, meal_name):
            self._log(f"  Food Item '{meal_name}' not matched — trying to continue.")

        # 4. Quantity  (default 1 if not in row)
        quantity = str(row.get("ItemQuantity", "1")).strip()
        self._fill_quantity(page, quantity)

        # 5. Date
        if check_date:
            self._fill_date(page, check_date)

        # 6. Save
        return self._click_save(page, name)

    # ── Retry wrapper ───────────────────────────────────────────────────

    def _process_with_retry(self, page: Page, row: dict, max_retries: int = 2) -> bool:
        delay = self.timeouts.get("retry_delay", 3)
        for attempt in range(max_retries + 1):
            if attempt > 0:
                self._log(f"  Retry {attempt}/{max_retries} for '{row['Name']}'...")
                time.sleep(delay)
            try:
                if self._submit_row(page, row):
                    return True
            except PlaywrightTimeoutError as e:
                self._log(f"  Timeout attempt {attempt + 1}: {e}")
            except Exception as e:
                self._log(f"  Error attempt {attempt + 1}: {e}")
        return False

    # ── Main entry point ────────────────────────────────────────────────

    def run(self, employee_rows: list) -> dict:
        self.success_count = 0
        self.failed_rows   = []
        total              = len(employee_rows)
        BROWSER_PROFILE_DIR.mkdir(parents=True, exist_ok=True)

        with sync_playwright() as pw:
            context = self._create_context(pw)
            page    = context.new_page()

            if not is_logged_in(page, self.config):
                self._log("Logging in...")
                perform_login(page, self.config)
            else:
                self._log("Using saved session.")

            for index, row in enumerate(employee_rows, start=1):
                if self._should_stop():
                    self._log("Stopped by user.")
                    break

                self._log(f"\n[{index}/{total}] ─────────────────────────")

                if self._process_with_retry(page, row, max_retries=2):
                    self.success_count += 1
                    self._log(f"  Row {index} succeeded.")
                else:
                    failed = dict(row)
                    failed["Error"] = "Failed after 3 attempts"
                    self.failed_rows.append(failed)
                    self._log(f"  Row {index} failed.")

                if self.progress_callback:
                    self.progress_callback(index, total)

            context.close()

        if self.failed_rows:
            self._export_failed()

        self._log(
            f"\n{'='*50}\n"
            f"  Succeeded : {self.success_count}\n"
            f"  Failed    : {len(self.failed_rows)}\n"
            f"{'='*50}"
        )

        return {
            "success_count": self.success_count,
            "failed_count":  len(self.failed_rows),
            "failed_rows":   self.failed_rows,
        }

    def _create_context(self, pw: Playwright) -> BrowserContext:
        headless = self.config.get("headless", False)
        self._log(f"Launching Chromium (headless={headless})...")
        return pw.chromium.launch_persistent_context(
            user_data_dir=str(BROWSER_PROFILE_DIR),
            headless=headless,
            args=["--start-maximized"],
            no_viewport=True,
        )

    def _export_failed(self) -> None:
        try:
            pd.DataFrame(self.failed_rows).to_excel(
                str(FAILED_ENTRIES_PATH), index=False, engine="openpyxl")
            self._log(f"Failed entries saved to: {FAILED_ENTRIES_PATH}")
        except Exception as e:
            self._log(f"Could not export failed entries: {e}")
