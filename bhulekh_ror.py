"""
Automate Bhulekh Odisha RoR lookup: old khatiyan then new khatiyan for a village.
"""

from __future__ import annotations

import argparse
import re
import sys
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from playwright.sync_api import Page, sync_playwright

# Enter via home URL; direct RoRView.aspx can redirect to BhulekhError.aspx without session.
SITE_HOME_URL = "https://bhulekh.ori.nic.in/"
ROR_VIEW_PATH = "RoRView.aspx"
ROR_FRONT_PATH = "CRoRFront_Uni.aspx"

DDL_DISTRICT = "#ctl00_ContentPlaceHolder1_ddlDistrict"
DDL_TAHSIL = "#ctl00_ContentPlaceHolder1_ddlTahsil"
DDL_VILLAGE = "#ctl00_ContentPlaceHolder1_ddlVillage"
DDL_KHATIYAN = "#ctl00_ContentPlaceHolder1_ddlBindData"
BTN_VIEW_ROR = "#ctl00_ContentPlaceHolder1_btnRORFront"
BTN_KHATIYAN_PAGE = "#btnKhatiyan"

# Pipili RI circle — village name → site option value
VILLAGE_MAP: dict[str, str | None] = {
    "Matipada - 2": "28",
    "G.S Nagar": "68",
    "Bharatipur": "58",
    "Gaopada": "37",
    "Bageswarpur": "61",
    "Dhanpur": "42",
    "Gobardhanpur": "71",
    "Atharabhag": "69",
    "Hasanpur": "65",
    "Orakol": "67",
    "Ujanipada": "66",
    "Makaraba": "55",
    "Barundei": "64",
    "Samalpur": "45",
}

DEFAULT_DISTRICT = "11"  # Puri
DEFAULT_TAHSIL = "3"  # Pipili
DEFAULT_VILLAGE = "28"  # Matipada - 2
DEFAULT_OLD_KHATA = "529/2174"
DEFAULT_NEW_KHATA = "529/2200"

NAVIGATION_TIMEOUT_MS = 90_000
POSTBACK_DELAY_SEC = 0.5
KHATIYAN_BACK_DELAY_SEC = 3.0
KHATIYAN_SELECT_ID = "ctl00_ContentPlaceHolder1_ddlBindData"

# Excel layout (1-based column indices)
COL_VILLAGE_NAME = 2  # B
COL_VILLAGE_CODE = 3  # C — Bhulekh village dropdown value
COL_OLD_KHATA = 4  # D
COL_NEW_KHATA = 5  # E
COL_TAX = 6  # F
COL_CESS = 8  # H
COL_REMARKS = 12  # L
COL_NEW_OWNER = 13  # M
COL_OLD_OWNER = 15  # O
COL_STATUS = 16  # P
HEADER_ROW = 6
DATA_START_ROW = 7
DEFAULT_EXCEL_PATH = Path(__file__).resolve().parent / "input.xlsx"
TEST_MODE_MAX_RECORDS = 5

HEADER_OLD_OWNER = "old owner"
HEADER_STATUS = "status"
STATUS_SUCCESS = "Success"
STATUS_FAILURE = "Failure"

# openpyxl rejects XML control characters in cell strings
_EXCEL_ILLEGAL_RE = re.compile(r"[\000-\010]|[\013-\014]|[\016-\037]")


@dataclass(frozen=True)
class Location:
    district: str = DEFAULT_DISTRICT
    tahasil: str = DEFAULT_TAHSIL
    village: str = DEFAULT_VILLAGE


@dataclass
class RoRScrapeResult:
    owner_name: str
    remarks: str = ""
    tax: str = ""
    cess: str = ""


def _wait_for_option_value(page: Page, selector: str, value: str, timeout: float = NAVIGATION_TIMEOUT_MS) -> None:
    page.wait_for_function(
        """([sel, val]) => {
            const el = document.querySelector(sel);
            if (!el) return false;
            return Array.from(el.options).some(o => o.value.trim() === val);
        }""",
        arg=[selector, value],
        timeout=timeout,
    )


def _wait_for_khatiyan_list(page: Page, timeout: float = NAVIGATION_TIMEOUT_MS) -> None:
    page.wait_for_function(
        """() => {
            const el = document.querySelector('#ctl00_ContentPlaceHolder1_ddlBindData');
            return el && el.options.length > 1;
        }""",
        timeout=timeout,
    )


def _selected_value(page: Page, selector: str) -> str:
    return page.locator(selector).evaluate("el => el.value.trim()")


def _wait_after_postback(page: Page, *, fast: bool) -> None:
    if fast:
        page.wait_for_load_state("domcontentloaded", timeout=NAVIGATION_TIMEOUT_MS)
    else:
        page.wait_for_load_state("networkidle", timeout=NAVIGATION_TIMEOUT_MS)
        time.sleep(POSTBACK_DELAY_SEC)


def ensure_location(
    page: Page,
    location: Location,
    *,
    fast: bool = False,
    khatiyan_only: bool = False,
) -> None:
    """Set district → tahasil → village if not already selected (ASP.NET postbacks)."""
    page.wait_for_selector(DDL_DISTRICT, state="visible")
    if khatiyan_only:
        _wait_for_khatiyan_list(page)
        return

    if _selected_value(page, DDL_DISTRICT) != location.district:
        page.select_option(DDL_DISTRICT, value=location.district)
        _wait_after_postback(page, fast=fast)
        _wait_for_option_value(page, DDL_TAHSIL, location.tahasil)

    if _selected_value(page, DDL_TAHSIL) != location.tahasil:
        page.select_option(DDL_TAHSIL, value=location.tahasil)
        _wait_after_postback(page, fast=fast)
        _wait_for_option_value(page, DDL_VILLAGE, location.village)

    if _selected_value(page, DDL_VILLAGE) != location.village:
        page.select_option(DDL_VILLAGE, value=location.village)
        _wait_after_postback(page, fast=fast)
        _wait_for_khatiyan_list(page)
    else:
        _wait_for_khatiyan_list(page)


def select_khatiyan_by_label(page: Page, khata_label: str) -> None:
    """Select khatiyan where option visible text matches khata_label (e.g. 529/2174)."""
    page.wait_for_selector(DDL_KHATIYAN, state="visible")
    khata_norm = khata_label.strip()
    target_value = page.evaluate(
        """([selectId, label]) => {
            const norm = (k) => {
                const parts = String(k).trim().split('/');
                if (parts.length === 2 && parts[0] !== '' && parts[1] !== '') {
                    const a = Number(parts[0]);
                    const b = Number(parts[1]);
                    if (!Number.isNaN(a) && !Number.isNaN(b)) {
                        return `${a}/${b}`;
                    }
                }
                return String(k).trim();
            };
            const want = norm(label);
            const el = document.getElementById(selectId);
            if (!el) return null;
            for (const opt of el.options) {
                const v = (opt.value || '').trim();
                if (!v || v.startsWith('Select')) continue;
                const t = (opt.text || '').trim();
                if (t === label || t.includes(label)) return opt.value;
                if (norm(t) === want) return opt.value;
            }
            return null;
        }""",
        [KHATIYAN_SELECT_ID, khata_norm],
    )

    if not target_value:
        raise ValueError(f"Khatiyan '{khata_label}' not found in dropdown")

    page.select_option(DDL_KHATIYAN, value=target_value)


def click_view_ror(page: Page) -> None:
    page.locator(BTN_VIEW_ROR).click()
    page.wait_for_url(f"**/{ROR_FRONT_PATH}**", timeout=NAVIGATION_TIMEOUT_MS)
    page.wait_for_load_state("domcontentloaded")


def scrape_ror_owner(page: Page) -> str:
    page.wait_for_selector("span[id$='_lblName']", timeout=NAVIGATION_TIMEOUT_MS)
    return page.locator("span[id$='_lblName']").first.inner_text().strip()


def scrape_ror_full(page: Page) -> RoRScrapeResult:
    page.wait_for_selector("span[id$='_lblName']", timeout=NAVIGATION_TIMEOUT_MS)
    return RoRScrapeResult(
        owner_name=page.locator("span[id$='_lblName']").first.inner_text().strip(),
        remarks=_text_or_empty(page, "span[id$='_lblSpecialCase']"),
        tax=_text_or_empty(page, "span[id$='_lblTax']"),
        cess=_text_or_empty(page, "span[id$='_lblSes']"),
    )


def _text_or_empty(page: Page, selector: str) -> str:
    loc = page.locator(selector)
    if loc.count() == 0:
        return ""
    return loc.first.inner_text().strip()


def open_ror_view(page: Page, *, fast: bool = False) -> None:
    page.goto(SITE_HOME_URL, wait_until="domcontentloaded", timeout=NAVIGATION_TIMEOUT_MS)
    if not fast:
        page.wait_for_load_state("networkidle", timeout=NAVIGATION_TIMEOUT_MS)
    if "BhulekhError.aspx" in page.url:
        raise RuntimeError(
            "Bhulekh returned an error page. Open the site in a normal browser and retry."
        )
    if ROR_VIEW_PATH not in page.url:
        page.goto(
            SITE_HOME_URL.rstrip("/") + "/" + ROR_VIEW_PATH,
            wait_until="domcontentloaded",
            timeout=NAVIGATION_TIMEOUT_MS,
        )
        if not fast:
            page.wait_for_load_state("networkidle", timeout=NAVIGATION_TIMEOUT_MS)
    page.wait_for_selector(DDL_DISTRICT, state="visible", timeout=NAVIGATION_TIMEOUT_MS)


def back_to_khatiyan_page(page: Page, *, fast: bool = False) -> None:
    page.locator(BTN_KHATIYAN_PAGE).click()
    page.wait_for_url("**/RoRView.aspx**", timeout=NAVIGATION_TIMEOUT_MS)
    _wait_after_postback(page, fast=fast)
    page.wait_for_selector(DDL_DISTRICT, state="visible", timeout=NAVIGATION_TIMEOUT_MS)
    if fast:
        _wait_for_khatiyan_list(page)
    else:
        time.sleep(KHATIYAN_BACK_DELAY_SEC)


def prepare_ror_view_page(page: Page, first_row: bool, *, fast: bool = False) -> None:
    """Land on RoRView with location ready to pick khatiyan (reuse browser between Excel rows)."""
    if first_row:
        open_ror_view(page, fast=fast)
        return
    if ROR_FRONT_PATH in page.url:
        back_to_khatiyan_page(page, fast=fast)
    elif ROR_VIEW_PATH not in page.url:
        open_ror_view(page, fast=fast)


def run_record(
    page: Page,
    location: Location,
    old_khata: str,
    new_khata: str,
    *,
    first_row: bool = True,
    fast: bool = False,
) -> dict[str, str]:
    prepare_ror_view_page(page, first_row, fast=fast)
    ensure_location(page, location, fast=fast)
    select_khatiyan_by_label(page, old_khata)
    click_view_ror(page)
    old_owner = scrape_ror_owner(page)

    back_to_khatiyan_page(page, fast=fast)
    ensure_location(page, location, fast=fast, khatiyan_only=fast)
    select_khatiyan_by_label(page, new_khata)
    click_view_ror(page)
    new_data = scrape_ror_full(page)

    return {
        "old_owner": old_owner,
        "new_owner": new_data.owner_name,
        "remarks": new_data.remarks,
        "tax": new_data.tax,
        "cess": new_data.cess,
    }


def sanitize_for_excel(value: Any) -> Any:
    if value is None or not isinstance(value, str):
        return value
    return _EXCEL_ILLEGAL_RE.sub("", value)


def is_row_success(status_value: Any) -> bool:
    if status_value is None:
        return False
    text = str(status_value).strip()
    return text == STATUS_SUCCESS


def is_row_failure(status_value: Any) -> bool:
    if status_value is None:
        return False
    text = str(status_value).strip()
    return text == STATUS_FAILURE or text.startswith(f"{STATUS_FAILURE}:")


def excel_last_row(ws: Any, start_row: int, test_mode: bool) -> int:
    if test_mode:
        return min(ws.max_row, start_row + TEST_MODE_MAX_RECORDS - 1)
    last = start_row - 1
    for r in range(start_row, ws.max_row + 1):
        if normalize_khata(ws.cell(r, COL_OLD_KHATA).value):
            last = r
    return max(last, start_row - 1)


def normalize_khata(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float):
        if value == int(value):
            return str(int(value))
        return str(value).strip()
    text = str(value).strip()
    if re.fullmatch(r"\d+\.0", text):
        return text[:-2]
    if "/" in text:
        left, right = text.split("/", 1)
        if left.isdigit() and right.isdigit():
            return f"{int(left)}/{int(right)}"
    return text


def normalize_village_code(value: Any, fallback: str) -> str:
    if value is None or value == "":
        return fallback
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    text = str(value).strip()
    if re.fullmatch(r"\d+\.0", text):
        return str(int(float(text)))
    return text


def location_for_row(ws: Any, row: int, default: Location) -> Location:
    village = normalize_village_code(ws.cell(row, COL_VILLAGE_CODE).value, default.village)
    return Location(
        district=default.district,
        tahasil=default.tahasil,
        village=village,
    )


def parse_amount(value: str) -> float | str:
    cleaned = value.replace(",", "").strip()
    if not cleaned:
        return ""
    try:
        return float(cleaned)
    except ValueError:
        return cleaned


def ensure_excel_headers(ws: Any) -> None:
    if not ws.cell(HEADER_ROW, COL_OLD_OWNER).value:
        ws.cell(HEADER_ROW, COL_OLD_OWNER).value = HEADER_OLD_OWNER
    if not ws.cell(HEADER_ROW, COL_STATUS).value:
        ws.cell(HEADER_ROW, COL_STATUS).value = HEADER_STATUS


def _failure_status_text(message: str, max_len: int = 240) -> str:
    clean = sanitize_for_excel(message) or ""
    clean = clean.replace("\n", " ").strip()
    if len(clean) > max_len:
        clean = clean[: max_len - 3] + "..."
    return f"{STATUS_FAILURE}: {clean}" if clean else STATUS_FAILURE


def write_row_failure(ws: Any, row: int, message: str) -> None:
    ws.cell(row, COL_OLD_OWNER).value = None
    ws.cell(row, COL_TAX).value = None
    ws.cell(row, COL_CESS).value = None
    ws.cell(row, COL_REMARKS).value = None
    ws.cell(row, COL_NEW_OWNER).value = None
    ws.cell(row, COL_STATUS).value = _failure_status_text(message)


def write_row_success(ws: Any, row: int, result: dict[str, str]) -> None:
    ws.cell(row, COL_OLD_OWNER).value = sanitize_for_excel(result["old_owner"])
    ws.cell(row, COL_NEW_OWNER).value = sanitize_for_excel(result["new_owner"])
    ws.cell(row, COL_REMARKS).value = sanitize_for_excel(result["remarks"])
    ws.cell(row, COL_TAX).value = parse_amount(result["tax"])
    ws.cell(row, COL_CESS).value = parse_amount(result["cess"])
    ws.cell(row, COL_STATUS).value = STATUS_SUCCESS


def process_excel(
    excel_path: Path,
    page: Page,
    location: Location,
    *,
    sheet_name: str | None,
    start_row: int,
    skip_success: bool,
    only_failed: bool,
    test_mode: bool,
    fast: bool,
) -> list[int]:
    wb = load_workbook(excel_path)
    ws = wb[sheet_name] if sheet_name else wb.active
    ensure_excel_headers(ws)

    last_row = excel_last_row(ws, start_row, test_mode)
    if test_mode:
        print(
            f"Test mode: processing rows {start_row}–{last_row} "
            f"({TEST_MODE_MAX_RECORDS} records max)"
        )
    elif only_failed:
        print("Only retrying rows marked Failure (skipping Success and blank status) through row", last_row)
    elif skip_success:
        print("Skipping rows already marked Success; processing the rest through row", last_row)

    failed_rows: list[int] = []
    browser_session_active = False

    row = start_row
    while row <= last_row:
        old_khata = normalize_khata(ws.cell(row, COL_OLD_KHATA).value)
        if not old_khata:
            row += 1
            continue

        new_khata = normalize_khata(ws.cell(row, COL_NEW_KHATA).value)
        status_value = ws.cell(row, COL_STATUS).value
        if only_failed:
            if not is_row_failure(status_value):
                row += 1
                continue
        elif skip_success and is_row_success(status_value):
            print(f"Row {row}: skipped (already success)")
            row += 1
            continue

        if not new_khata:
            msg = "missing new khata (column E)"
            print(f"Row {row}: {msg}")
            write_row_failure(ws, row, msg)
            failed_rows.append(row)
            _save_workbook(wb, excel_path)
            row += 1
            continue

        row_location = location_for_row(ws, row, location)
        village_name = ws.cell(row, COL_VILLAGE_NAME).value
        print(
            f"Row {row}: village={row_location.village}"
            f"{f' ({village_name})' if village_name else ''} "
            f"old={old_khata} new={new_khata}"
        )
        try:
            result = run_record(
                page,
                row_location,
                old_khata,
                new_khata,
                first_row=not browser_session_active,
                fast=fast,
            )
            write_row_success(ws, row, result)
            print(f"Row {row}: {STATUS_SUCCESS}")
            browser_session_active = True
        except KeyboardInterrupt:
            _save_workbook(wb, excel_path)
            raise
        except Exception as exc:
            msg = str(exc)
            print(f"Row {row}: {STATUS_FAILURE} — {msg}")
            failed_rows.append(row)
            try:
                write_row_failure(ws, row, msg)
            except Exception as write_exc:
                ws.cell(row, COL_STATUS).value = _failure_status_text(str(write_exc))
            try:
                open_ror_view(page, fast=fast)
                browser_session_active = True
            except Exception:
                browser_session_active = False

        _save_workbook(wb, excel_path)
        row += 1

    wb.close()
    return failed_rows


def _save_workbook(wb: Any, excel_path: Path) -> None:
    try:
        wb.save(excel_path)
    except OSError as exc:
        wb.close()
        raise OSError(
            f"Could not save {excel_path} (close the file in Excel and retry): {exc}"
        ) from exc


def apply_fast_network(page: Page) -> None:
    """Skip images/fonts/media to speed up postbacks (RoR data is in HTML)."""

    def _route(route: Any, request: Any) -> None:
        if request.resource_type in ("image", "font", "media"):
            route.abort()
        else:
            route.continue_()

    page.route("**/*", _route)


def launch_browser(playwright: Any, headless: bool, fast: bool) -> tuple[Any, Page]:
    browser = playwright.chromium.launch(
        headless=headless,
        args=["--disable-blink-features=AutomationControlled"],
    )
    context = browser.new_context(
        locale="en-IN",
        user_agent=(
            "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        ),
        viewport={"width": 1280, "height": 800},
    )
    page = context.new_page()
    page.set_default_timeout(NAVIGATION_TIMEOUT_MS)
    if fast:
        apply_fast_network(page)
    return browser, page


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Bhulekh RoR automation (old then new khatiyan)")
    parser.add_argument("--headless", action="store_true", help="Run browser headless")
    parser.add_argument("--district", default=DEFAULT_DISTRICT)
    parser.add_argument("--tahasil", default=DEFAULT_TAHSIL)
    parser.add_argument("--village", default=DEFAULT_VILLAGE)
    parser.add_argument("--old-khata", default=DEFAULT_OLD_KHATA)
    parser.add_argument("--new-khata", default=DEFAULT_NEW_KHATA)
    parser.add_argument(
        "--single",
        action="store_true",
        help="Run one khata pair from CLI flags instead of input.xlsx",
    )
    parser.add_argument(
        "--excel",
        type=Path,
        default=DEFAULT_EXCEL_PATH,
        help=f"Excel workbook to read/write (default: {DEFAULT_EXCEL_PATH.name})",
    )
    parser.add_argument("--sheet", default=None, help="Worksheet name (default: active sheet)")
    parser.add_argument("--start-row", type=int, default=DATA_START_ROW, help="First data row (default: 7)")
    parser.add_argument(
        "--skip-success",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="Skip rows already marked Success (default: on). Use --no-skip-success to redo all.",
    )
    parser.add_argument(
        "--only-failed",
        action="store_true",
        help="Retry only rows with Failure in column P (skip Success and rows not yet run)",
    )
    parser.add_argument(
        "--test",
        action="store_true",
        help=f"Test mode: only process first {TEST_MODE_MAX_RECORDS} data rows from --start-row",
    )
    parser.add_argument(
        "--fast",
        action="store_true",
        help="Faster waits (no 3s pause, lighter load waits, block images). Retry without if flaky.",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    location = Location(
        district=args.district,
        tahasil=args.tahasil,
        village=args.village,
    )

    with sync_playwright() as p:
        browser, page = launch_browser(p, args.headless, args.fast)
        try:
            if not args.single:
                excel_path = args.excel.resolve()
                if not excel_path.is_file():
                    print(f"Excel file not found: {excel_path}", file=sys.stderr)
                    return 1
                if args.fast:
                    print("Fast mode: shorter waits; use default mode if rows fail often.")
                failed = process_excel(
                    excel_path,
                    page,
                    location,
                    sheet_name=args.sheet,
                    start_row=args.start_row,
                    skip_success=args.skip_success,
                    only_failed=args.only_failed,
                    test_mode=args.test,
                    fast=args.fast,
                )
                print("--- Excel run complete ---")
                if failed:
                    print(f"Failed rows: {failed}")
                    return 1
                return 0

            result = run_record(
                page,
                location,
                args.old_khata,
                args.new_khata,
                first_row=True,
                fast=args.fast,
            )
        finally:
            browser.close()

    print("--- Bhulekh RoR result ---")
    for key, value in result.items():
        print(f"{key}: {value}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
