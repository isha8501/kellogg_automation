#!/usr/bin/env python3
"""
Kellogg's MGP Toolbox - Billing Numbers Scraper
Scrapes Billing Outbound & Inbound data and writes to Excel Inputs tab.

Outbound → Excel M-S (skip Layer Pick Cs Cnt):
  M=Shipment Count, N=Order Count, O=Order Line Count,
  P=Pallet Count (LPN), Q=Full Pallet Cnt (Units), R=Case Pick (Loose), S=Total Cases

Inbound → Excel D-F:
  D=Invoice Count (# RA), E=Pallet Count (Units), F=Received Qty (Cases)
"""

import asyncio
import re
import sys
import warnings
from datetime import datetime, date
from pathlib import Path

warnings.filterwarnings("ignore")

from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeout
from openpyxl import load_workbook

# ─── CONFIG ───────────────────────────────────────────────────────────────────
SCRIPT_DIR = Path(__file__).resolve().parent
SITE_URL = "https://kelloggs.mgptoolbox.com/"
BILLING_PAGE_URL = f"{SITE_URL}views/tools/361"
EXCEL_PATH = SCRIPT_DIR / "2026 Master - Accessorial daily numbers 2026 - Copy.xlsx"
OUTPUT_PATH = SCRIPT_DIR / "2026 Master - Accessorial daily numbers 2026 - Updated.xlsx"
BROWSER_DATA = SCRIPT_DIR / ".browser_data"
SESSION_STATE_PATH = SCRIPT_DIR / ".session_state.json"
SHEET_NAME = "Inputs"

# Playwright action timeout (0 = hang forever; use a real limit for clicks/waits)
DEFAULT_TIMEOUT_MS = 30000
ACTION_TIMEOUT_MS = 15000
KEEPALIVE_INTERVAL_SEC = 90

MONTHS = {
    "january": 1, "february": 2, "march": 3, "april": 4,
    "may": 5, "june": 6, "july": 7, "august": 8,
    "september": 9, "october": 10, "november": 11, "december": 12,
}


# ─── HELPERS ──────────────────────────────────────────────────────────────────

def get_credentials():
    """Prompt for login credentials interactively."""
    import getpass
    print("\n=== Kellogg's MGP Toolbox Login ===")
    username = input("Username: ").strip()
    password = getpass.getpass("Password: ").strip()
    return username, password


def get_excel_date_range():
    """Return min/max dates available in the Inputs sheet column C."""
    wb = load_workbook(EXCEL_PATH, read_only=True, data_only=True)
    ws = wb[SHEET_NAME]
    dates = []
    for row in ws.iter_rows(min_row=3, min_col=3, max_col=3):
        val = row[0].value
        if isinstance(val, datetime):
            dates.append(val.date())
        elif isinstance(val, date):
            dates.append(val)
    wb.close()
    return min(dates), max(dates) if dates else (None, None)


def get_date_range():
    """Prompt for the date range to scrape."""
    min_d, max_d = None, None
    try:
        min_d, max_d = get_excel_date_range()
        if min_d and max_d:
            print(f"\n(Excel Inputs tab has dates {min_d:%m/%d/%Y} through {max_d:%m/%d/%Y})")
    except Exception:
        pass

    print("\n=== Date Range ===")
    print("Enter dates in MM/DD/YYYY format")
    from_str = input("From date: ").strip()
    to_str = input("To date:   ").strip()
    from_dt = datetime.strptime(from_str, "%m/%d/%Y")
    to_dt = datetime.strptime(to_str, "%m/%d/%Y")

    if min_d and max_d:
        if from_dt.date() < min_d or to_dt.date() > max_d:
            print(
                f"\nWARNING: Your dates are outside the Excel Inputs range "
                f"({min_d:%m/%d/%Y} - {max_d:%m/%d/%Y}).\n"
                f"Data may scrape successfully but will NOT appear in the spreadsheet."
            )
            confirm = input("Continue anyway? (y/n): ").strip().lower()
            if confirm not in ("y", "yes"):
                sys.exit(0)

    return from_dt, to_dt


def parse_number(text):
    """Strip commas and convert to int; return 0 on failure."""
    try:
        return int(str(text).replace(",", "").strip())
    except (ValueError, AttributeError):
        return 0


def parse_date(text):
    """Parse M/D/YY or M/D/YYYY strings into a date."""
    text = str(text).strip()
    for fmt in ("%m/%d/%y", "%m/%d/%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def normalize_header(text):
    """Collapse whitespace/newlines in grid header labels."""
    return re.sub(r"\s+", " ", str(text).strip().lower())


def find_excel_row(ws, target_date):
    """Find the Inputs row where column C matches target_date."""
    for row in ws.iter_rows(min_row=3, min_col=3, max_col=3):
        cell = row[0]
        val = cell.value
        if val is None:
            continue
        if isinstance(val, datetime) and val.date() == target_date:
            return cell.row
        if isinstance(val, date) and val == target_date:
            return cell.row
    return None


def save_workbook_safe(wb, path):
    """Save workbook; if the file is locked, write to a timestamped copy instead."""
    try:
        wb.save(path)
        return path, None
    except PermissionError:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        alt_path = path.parent / f"{path.stem}_{stamp}{path.suffix}"
        wb.save(alt_path)
        return alt_path, path


def write_to_excel(excel_path, output_path, rows_data):
    """Write scraped data into the Inputs sheet."""
    wb = load_workbook(excel_path)
    ws = wb[SHEET_NAME]

    updated = 0
    not_found = []

    for entry in rows_data:
        target_date = entry["date"]
        row_idx = find_excel_row(ws, target_date)
        if row_idx is None:
            not_found.append(target_date.strftime("%m/%d/%Y"))
            continue

        ws.cell(row=row_idx, column=4).value = entry["inbound_invoice"]
        ws.cell(row=row_idx, column=5).value = entry["inbound_pallet"]
        ws.cell(row=row_idx, column=6).value = entry["inbound_received"]

        ws.cell(row=row_idx, column=13).value = entry["out_ship"]
        ws.cell(row=row_idx, column=14).value = entry["out_ord"]
        ws.cell(row=row_idx, column=15).value = entry["out_lines"]
        ws.cell(row=row_idx, column=16).value = entry["out_lpn"]
        ws.cell(row=row_idx, column=17).value = entry["out_units"]
        ws.cell(row=row_idx, column=18).value = entry["out_loose"]
        ws.cell(row=row_idx, column=19).value = entry["out_cases"]

        updated += 1
        print(f"  OK {target_date.strftime('%m/%d/%Y')} -> row {row_idx}")

    if not_found:
        print(f"\n  Warning: dates not found in spreadsheet: {', '.join(not_found)}")

    saved_path, blocked = save_workbook_safe(wb, output_path)
    print(f"\nSaved: {saved_path}")
    if blocked:
        print(f"  Note: Could not overwrite (file open in Excel): {blocked}")

    if output_path != excel_path:
        saved_copy, blocked_copy = save_workbook_safe(wb, excel_path)
        if blocked_copy is None:
            print(f"Also updated: {saved_copy}")
        else:
            print(f"  Note: Could not overwrite copy (file open in Excel): {blocked_copy}")

    print(f"Updated {updated} row(s).")
    if updated == 0 and rows_data:
        print("  Warning: scraped data exists but no matching dates were found in column C.")


def parse_month_year(text):
    """Parse 'June 2026' style text into (month_int, year_int)."""
    text = text.lower()
    for name, num in MONTHS.items():
        if name in text:
            year_match = re.search(r"\d{4}", text)
            if year_match:
                return (num, int(year_match.group()))
    return (0, 0)


def parse_date_value(text):
    """Parse a date string from an input field into a date object."""
    text = (text or "").strip()
    if not text or "select" in text.lower():
        return None
    for fmt in ("%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


SET_DATE_INPUT_JS = """
([index, dateStr]) => {
    const inputs = [...document.querySelectorAll('input[placeholder="Select Date"]')];
    const el = inputs[index];
    if (!el) return { ok: false, error: 'input not found' };
    el.focus();
    el.value = dateStr;
    el.dispatchEvent(new Event('input', { bubbles: true }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
    el.dispatchEvent(new Event('blur', { bubbles: true }));
    return { ok: true, value: el.value };
}
"""


# ─── BROWSER AUTOMATION ───────────────────────────────────────────────────────

async def create_browser_context(playwright):
    """Launch a persistent browser profile so cookies/session survive between runs."""
    BROWSER_DATA.mkdir(exist_ok=True)
    context = await playwright.chromium.launch_persistent_context(
        str(BROWSER_DATA),
        headless=False,
        viewport={"width": 1400, "height": 900},
        args=[
            "--disable-background-timer-throttling",
            "--disable-backgrounding-occluded-windows",
            "--disable-renderer-backgrounding",
        ],
    )
    context.set_default_timeout(DEFAULT_TIMEOUT_MS)
    context.set_default_navigation_timeout(DEFAULT_TIMEOUT_MS)
    return context


async def save_session(context):
    """Persist cookies/local storage so the next run can reuse the login."""
    try:
        await context.storage_state(path=str(SESSION_STATE_PATH))
    except Exception as exc:
        print(f"  Warning: could not save session state: {exc}")


async def keep_session_alive(page, stop_event):
    """Ping the site periodically so the server does not expire an idle session."""
    while not stop_event.is_set():
        try:
            await asyncio.wait_for(stop_event.wait(), timeout=KEEPALIVE_INTERVAL_SEC)
            break
        except asyncio.TimeoutError:
            pass

        if stop_event.is_set():
            break

        try:
            if not await is_logged_in(page):
                continue
            await page.evaluate(
                """() => {
                    document.dispatchEvent(new Event('mousemove'));
                    fetch(window.location.origin + '/views/homepage', {
                        credentials: 'include',
                        method: 'HEAD',
                    }).catch(() => {});
                }"""
            )
        except Exception:
            pass


async def is_login_page(page):
    """True when the login form is showing (including redirect URLs with path=/views/homepage)."""
    url_path = page.url.lower().split("?")[0]
    if url_path.endswith("/login") or "/views/login" in url_path:
        return True
    try:
        return await page.locator("#login").is_visible()
    except Exception:
        return False


async def is_logged_in(page):
    """Return True only when the homepage dashboard is actually visible."""
    if await is_login_page(page):
        return False
    url_path = page.url.lower().split("?")[0]
    if url_path.endswith("/homepage") or url_path.endswith("/views/homepage"):
        return True
    try:
        return await page.get_by_text("Welcome to M.Toolbox").is_visible()
    except Exception:
        return False


async def require_authenticated(page, context):
    """Ensure we are logged in; re-prompt if the saved session expired."""
    await page.goto(f"{SITE_URL}views/homepage", wait_until="networkidle")

    if await is_logged_in(page):
        print("  Logged in.")
        return

    print("  Session expired — login required.")
    username, password = get_credentials()
    await login(page, username, password)
    await wait_for_authenticated(page)
    await save_session(context)

    if not await is_logged_in(page):
        raise RuntimeError("Login failed. Complete authentication in the browser and retry.")
    print("  Login successful.")


async def ensure_homepage(page):
    """Navigate to the dashboard if we are logged in but not on the homepage."""
    if await is_login_page(page):
        raise RuntimeError("Session expired — on login page. Run the script again to log in.")
    if await is_logged_in(page):
        return
    await page.goto(f"{SITE_URL}views/homepage", wait_until="networkidle")
    if not await is_logged_in(page):
        raise RuntimeError("Not on the homepage after login. Complete authentication and retry.")


async def save_debug_screenshot(page, name):
    """Save a screenshot when scraping fails to help troubleshoot."""
    path = SCRIPT_DIR / name
    try:
        await page.screenshot(path=str(path), full_page=True)
        print(f"  Debug screenshot saved: {path.name}")
    except Exception:
        pass


async def login(page, username, password):
    """Fill the M.Toolbox login form (username + password fields)."""
    await page.goto(SITE_URL, wait_until="networkidle", timeout=60000)

    if await is_logged_in(page):
        print("  Already logged in (saved session).")
        return

    await page.wait_for_selector("#login", timeout=30000)
    await page.fill("#login", username)
    await page.fill("#password", password)
    await page.click('button.btn-primary:has-text("Login")')
    await page.wait_for_timeout(2000)


async def wait_for_authenticated(page):
    """
    Wait until login + email verification are complete.
    Prompts for verification code if the site shows that step.
    """
    if await is_logged_in(page):
        return

    # Email verification code step (if shown)
    code_selectors = [
        'input[placeholder*="code" i]',
        'input[name*="code" i]',
        'input[placeholder*="verification" i]',
        'input[autocomplete="one-time-code"]',
    ]
    for selector in code_selectors:
        try:
            code_input = page.locator(selector).first
            if await code_input.is_visible(timeout=3000):
                code = input("\nEnter the verification code sent to your email: ").strip()
                await code_input.fill(code)
                await page.click(
                    'button[type="submit"], button:has-text("Verify"), '
                    'button:has-text("Submit"), button.btn-primary'
                )
                await page.wait_for_timeout(2000)
                break
        except PlaywrightTimeout:
            continue

    if await is_logged_in(page):
        return

    print("\n=== Finish login in the browser ===")
    print("Complete any remaining steps (verification, etc.).")
    print("Press Enter here once you see 'Welcome to M.Toolbox'...")
    await asyncio.get_event_loop().run_in_executor(None, input)

    await page.wait_for_url("**/homepage**")
    await page.wait_for_selector("text=Welcome to M.Toolbox")


async def on_billing_numbers_page(page):
    """True only when the Billing Numbers filter form is visibly on screen."""
    try:
        if await page.get_by_text("Welcome to M.Toolbox").is_visible():
            return False

        if not await page.get_by_role("button", name="Submit").is_visible():
            return False

        date_inputs = page.locator('input[placeholder="Select Date"]')
        visible_dates = 0
        for i in range(await date_inputs.count()):
            if await date_inputs.nth(i).is_visible():
                visible_dates += 1
        if visible_dates < 2:
            return False

        # Billing Outbound panel only exists on the real billing page
        return await page.locator(".card-title").get_by_text(
            "Billing Outbound", exact=True
        ).first.is_visible()
    except Exception:
        return False


OPEN_QUICK_LINKS_JS = """
() => {
    const roots = [
        ...document.querySelectorAll('[class*="toolbar"], [class*="sidebar"], [class*="sidenav"], aside, nav'),
        document.body,
    ];
    for (const root of roots) {
        for (const el of root.querySelectorAll('span, div, a, button, label')) {
            const text = (el.textContent || '').replace(/\\s+/g, ' ').trim();
            if (text !== 'Quick Links') continue;
            const r = el.getBoundingClientRect();
            if (r.width < 1 || r.height < 1 || r.left > 250) continue;
            let target = el;
            for (let i = 0; i < 6; i++) {
                const p = target.parentElement;
                if (!p) break;
                if (/toolbar|sidebar|nav|item|link/i.test(p.className || '')) {
                    target = p;
                    break;
                }
                target = p;
            }
            target.click();
            return true;
        }
    }
    return false;
}
"""


async def click_quick_links(page):
    """Click the Quick Links button in the left toolbar."""
    if await is_login_page(page):
        raise RuntimeError("On login page — cannot open Quick Links. Log in first.")

    toolbar = page.locator(
        '[class*="toolbar"], [class*="sidebar"], [class*="sidenav"], aside, nav'
    ).first
    ql = toolbar.get_by_text("Quick Links", exact=True)
    if await ql.count() > 0:
        try:
            await ql.click(timeout=ACTION_TIMEOUT_MS)
            return
        except Exception as exc:
            print(f"    Toolbar click failed: {exc}")

    if await page.evaluate(OPEN_QUICK_LINKS_JS):
        return

    # Last resort: leftmost Quick Links on screen
    all_ql = page.get_by_text("Quick Links", exact=True)
    for i in range(await all_ql.count()):
        box = await all_ql.nth(i).bounding_box()
        if box and box["x"] < 250:
            await all_ql.nth(i).click(timeout=ACTION_TIMEOUT_MS)
            return

    raise RuntimeError("Could not click Quick Links in the left toolbar.")

CLICK_MENU_ITEM_JS = """
(itemText) => {
    const clean = (s) => (s || '').replace(/\\s+/g, ' ').trim();
    const inFlyout = (el) => {
        const r = el.getBoundingClientRect();
        return r.width > 0 && r.height > 0 && r.left > 120 && r.top > 60;
    };
    for (const a of document.querySelectorAll('a')) {
        if (clean(a.textContent) === itemText && inFlyout(a)) {
            a.click();
            return true;
        }
    }
    const matches = [...document.querySelectorAll('span, div, li, label')].filter((el) => {
        return clean(el.textContent) === itemText && inFlyout(el);
    });
    matches.sort((a, b) => a.textContent.length - b.textContent.length);
    for (const el of matches) {
        const target = el.closest('a, [routerlink], [ng-reflect-router-link], li, button') || el;
        target.click();
        return true;
    }
    return false;
}
"""

CLEAR_MENU_SEARCH_JS = """
() => {
    const search = document.querySelector('#search-box, input[placeholder="Search"]');
    if (!search) return false;
    search.value = '';
    search.dispatchEvent(new Event('input', { bubbles: true }));
    search.dispatchEvent(new Event('change', { bubbles: true }));
    return true;
}
"""

FIND_BILLING_LINK_JS = """
() => {
    const clean = (s) => (s || '').replace(/\\s+/g, ' ').trim();
    const inFlyout = (el) => {
        const r = el.getBoundingClientRect();
        return r.width > 0 && r.height > 0 && r.left > 120;
    };
    for (const a of document.querySelectorAll('a[href]')) {
        if (clean(a.textContent) === 'Billing Numbers' && inFlyout(a)) {
            return { ok: true, href: a.href, method: 'anchor' };
        }
    }
    for (const el of document.querySelectorAll('[routerlink], [ng-reflect-router-link]')) {
        if (clean(el.textContent) !== 'Billing Numbers' || !inFlyout(el)) continue;
        const route = el.getAttribute('routerlink') || el.getAttribute('ng-reflect-router-link');
        if (route) return { ok: true, route, method: 'routerlink' };
    }
    const items = [...document.querySelectorAll('span, div, li, label')].filter((el) => {
        return clean(el.textContent) === 'Billing Numbers' && inFlyout(el);
    });
    items.sort((a, b) => a.textContent.length - b.textContent.length);
    for (const el of items) {
        const target = el.closest('a, [routerlink], [ng-reflect-router-link], li') || el;
        return { ok: true, method: 'click-target', tag: target.tagName };
    }
    return { ok: false };
}
"""

CLICK_BILLING_NUMBERS_JS = """
() => {
    const clean = (s) => (s || '').replace(/\\s+/g, ' ').trim();
    const inFlyout = (el) => {
        const r = el.getBoundingClientRect();
        return r.width > 0 && r.height > 0 && r.left > 120;
    };
    for (const a of document.querySelectorAll('a[href]')) {
        if (clean(a.textContent) === 'Billing Numbers' && inFlyout(a)) {
            a.click();
            return { ok: true, method: 'anchor' };
        }
    }
    const items = [...document.querySelectorAll('span, div, li, label, a')].filter((el) => {
        return clean(el.textContent) === 'Billing Numbers' && inFlyout(el);
    });
    items.sort((a, b) => a.textContent.length - b.textContent.length);
    for (const el of items) {
        const target = el.closest('a, [routerlink], [ng-reflect-router-link], li') || el;
        target.dispatchEvent(new MouseEvent('mousedown', { bubbles: true }));
        target.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
        target.dispatchEvent(new MouseEvent('click', { bubbles: true }));
        target.click();
        return { ok: true, method: 'element', tag: target.tagName };
    }
    return { ok: false };
}
"""

WAIT_MENU_OPEN_JS = """
() => {
    const closeBtn = [...document.querySelectorAll('button')].find(
        (b) => b.textContent.trim() === 'Close' && b.offsetParent !== null
    );
    if (closeBtn) return true;
    return [...document.querySelectorAll('*')].some((el) => {
        return el.textContent.trim() === 'Inventory'
            && el.offsetParent !== null
            && el.getBoundingClientRect().left > 100;
    });
}
"""


async def scroll_to_filters(page):
    """Scroll the Site/Client/From/To filter row into view."""
    submit_btn = page.get_by_role("button", name="Submit")
    await submit_btn.scroll_into_view_if_needed()
    await page.wait_for_timeout(300)


GET_MENU_ROUTES_JS = """
() => {
    const clean = (s) => (s || '').replace(/\\s+/g, ' ').trim();
    const routes = [];
    for (const el of document.querySelectorAll('a, [routerlink], [ng-reflect-router-link], span, div, li')) {
        const text = clean(el.textContent);
        if (!text) continue;
        const r = el.getBoundingClientRect();
        if (r.width < 1 || r.height < 1 || r.left < 100) continue;
        routes.push({
            text,
            href: el.href || null,
            route: el.getAttribute('routerlink') || el.getAttribute('ng-reflect-router-link'),
            x: r.left,
            y: r.top,
            w: r.width,
            h: r.height,
        });
    }
    return routes;
}
"""

CLICK_INVENTORY_CATEGORY_JS = """
() => {
    const clean = (s) => (s || '').replace(/\\s+/g, ' ').trim();
    const items = [...document.querySelectorAll('*')].filter((el) => {
        if (clean(el.textContent) !== 'Inventory') return false;
        if (el.children.length > 6) return false;
        const r = el.getBoundingClientRect();
        return r.left > 100 && r.left < 600 && r.width > 40 && r.height > 10;
    });
    items.sort((a, b) => a.getBoundingClientRect().top - b.getBoundingClientRect().top);
    for (const el of items) {
        (el.closest('div, li, button, a') || el).click();
        return true;
    }
    return false;
}
"""


async def billing_numbers_visible_in_menu(page):
    """True when exact 'Billing Numbers' link is visible inside the flyout menu."""
    items = page.get_by_text("Billing Numbers", exact=True)
    for i in range(await items.count()):
        box = await items.nth(i).bounding_box()
        if box and box["x"] > 100 and box["width"] > 0 and box["height"] > 0:
            return True
    return False


async def click_flyout_item(page, text, exact=True):
    """Click a menu item inside the Quick Links flyout (not the sidebar)."""
    items = page.get_by_text(text, exact=exact)
    for i in range(await items.count()):
        box = await items.nth(i).bounding_box()
        if box and box["x"] > 120 and box["y"] > 60:
            await items.nth(i).click(timeout=ACTION_TIMEOUT_MS)
            return True
    return await page.evaluate(CLICK_MENU_ITEM_JS, text)


async def clear_menu_search(page):
    """Clear the Quick Links search box (search collapses submenus)."""
    await page.evaluate(CLEAR_MENU_SEARCH_JS)
    search = page.locator('#search-box, input[placeholder="Search" i]')
    if await search.count() > 0:
        await search.first.fill("")
    await page.wait_for_timeout(500)


async def expand_inventory_menu(page):
    """Expand Inventory so Billing Numbers appears underneath."""
    print("  Expanding Inventory...")
    await clear_menu_search(page)

    if await billing_numbers_visible_in_menu(page):
        print("  Billing Numbers already visible in menu.")
        return

    if not await click_flyout_item(page, "Inventory", exact=True):
        await page.evaluate(CLICK_INVENTORY_CATEGORY_JS)
    await page.wait_for_timeout(1000)

    if not await billing_numbers_visible_in_menu(page):
        await page.evaluate(CLICK_INVENTORY_CATEGORY_JS)
        await page.wait_for_timeout(1000)

    if not await billing_numbers_visible_in_menu(page):
        routes = await page.evaluate(GET_MENU_ROUTES_JS)
        names = [r["text"] for r in routes if "Billing" in r["text"]]
        raise RuntimeError(
            f"Billing Numbers not visible after expanding Inventory. "
            f"Menu items with 'Billing': {names}"
        )
    print("  Billing Numbers link visible in menu.")


async def wait_for_billing_page(page, timeout_ms=30000):
    """Poll until the Billing Numbers page is fully loaded."""
    for _ in range(timeout_ms // 1000):
        if await on_billing_numbers_page(page):
            return True
        await page.wait_for_timeout(1000)
    return False


async def goto_billing_via_link(page):
    """Navigate directly if the menu exposes a href or Angular route."""
    link = await page.evaluate(FIND_BILLING_LINK_JS)
    print(f"    Link info: {link}")
    if not link.get("ok"):
        return False
    if link.get("href"):
        await page.goto(link["href"], wait_until="networkidle")
        return True
    if link.get("route"):
        route = link["route"].lstrip("/")
        await page.goto(f"{SITE_URL}{route}", wait_until="networkidle")
        return True
    return False


async def click_billing_numbers_in_menu(page):
    """Click the Billing Numbers item under Inventory."""
    print("  Opening Billing Numbers...")

    routes = await page.evaluate(GET_MENU_ROUTES_JS)
    for route in routes:
        if route.get("text") != "Billing Numbers":
            continue
        print(f"    Found menu route: {route}")
        if route.get("href") and "login" not in route["href"].lower():
            await page.goto(route["href"], wait_until="networkidle")
            return True
        if route.get("route"):
            path = route["route"].lstrip("/")
            await page.goto(f"{SITE_URL}{path}", wait_until="networkidle")
            return True

    if await goto_billing_via_link(page):
        print("    Navigated via link URL.")
        return True

    items = page.get_by_text("Billing Numbers", exact=True)
    for i in range(await items.count()):
        box = await items.nth(i).bounding_box()
        if not box or box["x"] < 100:
            continue
        print(f"    Clicking Billing Numbers at ({box['x']}, {box['y']})...")
        await items.nth(i).scroll_into_view_if_needed()
        await page.mouse.click(box["x"] + box["width"] / 2, box["y"] + box["height"] / 2)
        await page.wait_for_timeout(1000)
        return True

    result = await page.evaluate(CLICK_BILLING_NUMBERS_JS)
    print(f"    JS click result: {result}")
    return result.get("ok", False)


async def wait_for_billing_form(page):
    """Wait until the Billing Numbers filter form is ready."""
    await page.wait_for_selector(
        'input[placeholder="Select Date"]',
        state="visible",
        timeout=ACTION_TIMEOUT_MS,
    )
    await page.wait_for_timeout(1000)


async def navigate_to_billing(page):
    """Go to Billing Numbers — direct URL first, menu as fallback."""
    if await on_billing_numbers_page(page):
        print("  Already on Billing Numbers page.")
        await scroll_to_filters(page)
        return

    await ensure_homepage(page)

    print("  Navigating directly to Billing Numbers...")
    await page.goto(BILLING_PAGE_URL, wait_until="networkidle")
    await page.wait_for_timeout(2000)
    if await on_billing_numbers_page(page):
        await wait_for_billing_form(page)
        await scroll_to_filters(page)
        print("  Billing Numbers page loaded.")
        return

    print("  Direct URL failed, using Quick Links menu...")
    await ensure_homepage(page)
    print("  Opening Quick Links menu...")
    await click_quick_links(page)
    await page.wait_for_function(WAIT_MENU_OPEN_JS, timeout=ACTION_TIMEOUT_MS)
    print("  Quick Links menu open.")

    await expand_inventory_menu(page)

    if not await click_billing_numbers_in_menu(page):
        await save_debug_screenshot(page, "debug_navigation.png")
        raise RuntimeError("Could not click Billing Numbers in the menu.")

    if not await wait_for_billing_page(page):
        await save_debug_screenshot(page, "debug_navigation.png")
        raise RuntimeError(
            "Billing Numbers page did not load. See debug_navigation.png."
        )

    await wait_for_billing_form(page)
    await scroll_to_filters(page)
    print("  Billing Numbers page loaded.")


CLIENT_IS_SNACKS_JS = """
() => {
    const labels = [...document.querySelectorAll('label')];
    const clientLabel = labels.find((l) => (l.textContent || '').includes('Client'));
    if (!clientLabel) return false;
    let node = clientLabel.parentElement;
    for (let i = 0; i < 5; i++) {
        if (!node) break;
        const text = (node.textContent || '').replace(/\\s+/g, ' ').trim();
        if (/\\bSNACKS\\b/.test(text) && !/Lewisville/.test(text)) return true;
        node = node.parentElement;
    }
    return false;
}
"""

OPEN_CLIENT_DROPDOWN_JS = """
() => {
    const clickTarget = (el) => {
        const inner = el.querySelector(
            '.p-multiselect-trigger, .p-dropdown-trigger, .ng-select-container, '
            + '.ng-arrow-wrapper, .mat-mdc-select-trigger, [role="combobox"], input'
        ) || el;
        inner.click();
    };
    const widgets = [
        ...document.querySelectorAll(
            'p-multiselect, p-dropdown, ng-select, mat-select, '
            + '[class*="p-multiselect"], [class*="p-dropdown"], [class*="ng-select"]'
        ),
    ];
    if (widgets.length >= 2) {
        clickTarget(widgets[1]);
        return { ok: true, method: 'second-widget', tag: widgets[1].tagName, count: widgets.length };
    }
    const labels = [...document.querySelectorAll('label')];
    const clientLabel = labels.find((l) => (l.textContent || '').includes('Client'));
    if (clientLabel) {
        let node = clientLabel.parentElement;
        for (let i = 0; i < 6; i++) {
            if (!node) break;
            const w = node.querySelector(
                'p-multiselect, p-dropdown, ng-select, mat-select, [role="combobox"]'
            );
            if (w) {
                clickTarget(w);
                return { ok: true, method: 'client-label', tag: w.tagName };
            }
            node = node.parentElement;
        }
    }
    const choose = [...document.querySelectorAll('*')].find(
        (el) => (el.textContent || '').trim() === 'Choose'
    );
    if (choose) {
        (choose.closest('p-multiselect, p-dropdown, ng-select, mat-select, div') || choose).click();
        return { ok: true, method: 'choose' };
    }
    return { ok: false, widgets: widgets.length };
}
"""

WAIT_CLIENT_OPTIONS_JS = """
() => {
    const inClientMenu = (el) => {
        const r = el.getBoundingClientRect();
        return r.width > 0 && r.height > 0 && r.left > 150 && r.top > 80 && r.top < 700;
    };
    const hasKellogg = [...document.querySelectorAll('*')].some(
        (el) => (el.textContent || '').trim() === 'KELLOGG' && inClientMenu(el)
    );
    const hasSnacks = [...document.querySelectorAll('*')].some(
        (el) => (el.textContent || '').trim() === 'SNACKS' && inClientMenu(el)
    );
    return hasKellogg && hasSnacks;
}
"""

CLICK_SNACKS_OPTION_JS = """
() => {
    const inClientMenu = (el) => {
        const r = el.getBoundingClientRect();
        return r.width > 0 && r.height > 0 && r.left > 150 && r.top > 80 && r.top < 700;
    };

    const findOptionCheckbox = (name) => {
        const textEls = [...document.querySelectorAll('span, label, div')].filter((el) => {
            return (el.textContent || '').trim() === name && inClientMenu(el);
        });
        for (const el of textEls) {
            let node = el;
            for (let i = 0; i < 8; i++) {
                if (!node) break;
                const cb = node.querySelector('input[type="checkbox"]');
                if (cb && inClientMenu(cb)) {
                    return { checkbox: cb, label: el };
                }
                const parent = node.parentElement;
                if (parent) {
                    const parentCb = parent.querySelector('input[type="checkbox"]');
                    if (parentCb && inClientMenu(parentCb)) {
                        return { checkbox: parentCb, label: el };
                    }
                }
                node = node.parentElement;
            }
        }
        return null;
    };

    const kellogg = findOptionCheckbox('KELLOGG');
    const snacks = findOptionCheckbox('SNACKS');
    if (!snacks) {
        return { ok: false, error: 'SNACKS option not found', hasKellogg: !!kellogg };
    }

    if (kellogg && kellogg.checkbox.checked) {
        kellogg.checkbox.click();
    }
    if (!snacks.checkbox.checked) {
        snacks.checkbox.click();
    }
    if (!snacks.checkbox.checked) {
        snacks.label.click();
    }

    return {
        ok: snacks.checkbox.checked,
        method: 'snacks-row-checkbox',
        kelloggChecked: kellogg ? kellogg.checkbox.checked : null,
    };
}
"""

GET_SNACKS_CHECKBOX_POINT_JS = """
() => {
    const inClientMenu = (el) => {
        const r = el.getBoundingClientRect();
        return r.width > 0 && r.height > 0 && r.left > 150 && r.top > 80 && r.top < 700;
    };
    const snacksEl = [...document.querySelectorAll('span, label, div')].find((node) => {
        return (node.textContent || '').trim() === 'SNACKS' && inClientMenu(node);
    });
    if (!snacksEl) return null;

    let node = snacksEl;
    for (let i = 0; i < 8; i++) {
        if (!node) break;
        const cb = node.querySelector('input[type="checkbox"]');
        if (cb && inClientMenu(cb)) {
            const r = cb.getBoundingClientRect();
            return { x: r.left + r.width / 2, y: r.top + r.height / 2, target: 'checkbox' };
        }
        node = node.parentElement;
    }

    const r = snacksEl.getBoundingClientRect();
    return { x: r.left + r.width / 2, y: r.top + r.height / 2, target: 'label' };
}
"""


async def close_open_overlays(page):
    """Close any open dropdown or datepicker."""
    await page.keyboard.press("Escape")
    await page.wait_for_timeout(300)


async def client_is_snacks(page):
    """Return True if the Client field already shows SNACKS."""
    return await page.evaluate(CLIENT_IS_SNACKS_JS)


async def open_client_dropdown(page):
    """Click the Client field dropdown (the one showing 'Choose')."""
    client_row = page.locator("label").filter(has_text=re.compile(r"Client")).locator("xpath=..")
    choose_in_client = client_row.get_by_text("Choose", exact=True)
    if await choose_in_client.count() > 0:
        await choose_in_client.first.click(timeout=ACTION_TIMEOUT_MS)
        return True

    choose = page.get_by_text("Choose", exact=True)
    if await choose.count() > 0:
        await choose.first.click(timeout=ACTION_TIMEOUT_MS)
        return True

    result = await page.evaluate(OPEN_CLIENT_DROPDOWN_JS)
    print(f"    JS open: {result}")
    return result.get("ok", False)


async def wait_for_client_options(page):
    """Wait until KELLOGG and SNACKS are visible in the open Client dropdown."""
    await page.wait_for_function(WAIT_CLIENT_OPTIONS_JS, timeout=ACTION_TIMEOUT_MS)
    await page.wait_for_timeout(500)


async def click_snacks_option(page):
    """Select SNACKS by name in the Client dropdown (uncheck KELLOGG if needed)."""
    print("    Clicking SNACKS...")

    result = await page.evaluate(CLICK_SNACKS_OPTION_JS)
    print(f"    JS result: {result}")
    if result.get("ok"):
        return True

    point = await page.evaluate(GET_SNACKS_CHECKBOX_POINT_JS)
    if point:
        print(
            f"    Mouse click on SNACKS {point.get('target', 'element')} "
            f"at ({point['x']}, {point['y']})..."
        )
        await page.mouse.click(point["x"], point["y"])
        await page.wait_for_timeout(400)
        retry = await page.evaluate(CLICK_SNACKS_OPTION_JS)
        if retry.get("ok"):
            print(f"    Retry JS result: {retry}")
            return True

    snacks_items = page.get_by_text("SNACKS", exact=True)
    for i in range(await snacks_items.count()):
        box = await snacks_items.nth(i).bounding_box()
        if box and box["x"] > 150 and box["y"] > 80:
            await page.mouse.click(box["x"] + box["width"] / 2, box["y"] + box["height"] / 2)
            await page.wait_for_timeout(400)
            retry = await page.evaluate(CLICK_SNACKS_OPTION_JS)
            if retry.get("ok"):
                print(f"    Retry JS result: {retry}")
                return True

    return False


async def select_client_snacks(page):
    """Open the Client dropdown and select SNACKS."""
    if not await on_billing_numbers_page(page):
        raise RuntimeError("Cannot select SNACKS — not on the Billing Numbers page.")

    print("  Selecting client SNACKS...")
    await close_open_overlays(page)
    await scroll_to_filters(page)
    await wait_for_billing_form(page)

    if await client_is_snacks(page):
        print("  Client already set to SNACKS.")
        return

    print("    Opening Client dropdown...")
    if not await open_client_dropdown(page):
        raise RuntimeError("Could not open the Client dropdown.")

    print("    Waiting for KELLOGG / SNACKS options...")
    try:
        await wait_for_client_options(page)
    except PlaywrightTimeout:
        # Dropdown may already be open from first click — try opening again
        await open_client_dropdown(page)
        await wait_for_client_options(page)

    if not await click_snacks_option(page):
        raise RuntimeError("Could not select SNACKS in the Client dropdown.")

    await page.wait_for_timeout(500)
    await page.keyboard.press("Escape")
    await page.wait_for_timeout(400)

    if not await client_is_snacks(page):
        print("    SNACKS not shown yet — reopening dropdown to fix selection...")
        await open_client_dropdown(page)
        await wait_for_client_options(page)
        if not await click_snacks_option(page):
            raise RuntimeError("Could not select SNACKS in the Client dropdown.")
        await page.wait_for_timeout(500)
        await page.keyboard.press("Escape")
        await page.wait_for_timeout(400)

    if not await client_is_snacks(page):
        raise RuntimeError("Client field does not show SNACKS after selection.")
    print("  SNACKS selected.")


async def get_date_input_value(date_input):
    """Read the current value from a date input."""
    current_val = (await date_input.input_value()).strip()
    if not current_val:
        current_val = await date_input.evaluate(
            "el => (el.value || el.getAttribute('value') || '').trim()"
        )
    return current_val


async def type_date_into_input(page, date_input, date_str):
    """Type a date string directly into the input field."""
    await date_input.click(timeout=ACTION_TIMEOUT_MS)
    await page.wait_for_timeout(200)
    await date_input.press("Control+a")
    await date_input.fill(date_str)
    await date_input.press("Tab")
    await page.wait_for_timeout(300)


async def pick_calendar_day(page, target_dt):
    """Navigate the visible bs-datepicker and click the target day."""
    calendar = page.locator(".bs-datepicker").last
    try:
        await calendar.wait_for(state="visible", timeout=5000)
    except PlaywrightTimeout:
        return False

    target_month_year = (target_dt.month, target_dt.year)
    for _ in range(48):
        header = calendar.locator(".bs-datepicker-head button.current").first
        try:
            header_text = await header.inner_text(timeout=1500)
        except PlaywrightTimeout:
            break

        current = parse_month_year(header_text)
        if current == target_month_year:
            break
        if current == (0, 0):
            return False
        if current < target_month_year:
            await calendar.locator(".bs-datepicker-head button.next").first.click()
        else:
            await calendar.locator(".bs-datepicker-head button.previous").first.click()
        await page.wait_for_timeout(250)

    day = str(target_dt.day)
    day_cells = calendar.locator("table td span:not(.is-other-month)")
    for i in range(await day_cells.count()):
        cell = day_cells.nth(i)
        if (await cell.inner_text()).strip() == day:
            await cell.click()
            return True
    return False


async def set_date_field(page, index, target_dt):
    """Set From (0) or To (1) and verify the value matches the target."""
    date_str = target_dt.strftime("%m/%d/%Y")
    target_date = target_dt.date()
    label = "From" if index == 0 else "To"
    print(f"  Setting {label} date to {date_str}...")
    await close_open_overlays(page)
    await scroll_to_filters(page)

    date_inputs = page.locator('input[placeholder="Select Date"]')
    if await date_inputs.count() < 2:
        raise RuntimeError("Could not find From/To date inputs on Billing Numbers page.")

    date_input = date_inputs.nth(index)
    await date_input.scroll_into_view_if_needed()

    async def verify_date():
        val = await get_date_input_value(date_input)
        return parse_date_value(val) == target_date, val

    await type_date_into_input(page, date_input, date_str)
    ok, current_val = await verify_date()
    if ok:
        print(f"    {label} date set to {current_val}")
        return

    result = await page.evaluate(SET_DATE_INPUT_JS, [index, date_str])
    print(f"    JS date fill: {result}")
    await page.wait_for_timeout(300)
    ok, current_val = await verify_date()
    if ok:
        print(f"    {label} date set to {current_val}")
        return

    await close_open_overlays(page)
    await date_input.click(timeout=ACTION_TIMEOUT_MS)
    await page.wait_for_timeout(500)
    if await pick_calendar_day(page, target_dt):
        await page.wait_for_timeout(300)
        await close_open_overlays(page)
        ok, current_val = await verify_date()
        if ok:
            print(f"    {label} date set to {current_val}")
            return

    ok, current_val = await verify_date()
    if not current_val or "select" in current_val.lower():
        raise RuntimeError(f"{label} date was not set (still empty).")
    raise RuntimeError(f"{label} date is wrong: got {current_val}, expected {date_str}")


async def wait_for_billing_data(page):
    """Wait until the top Billing Outbound/Inbound panels show table data."""
    print("  Waiting for billing data to load...")
    await page.wait_for_function(
        """() => {
            const titles = ['Billing Outbound', 'Billing Inbound'];
            for (const title of titles) {
                const heading = [...document.querySelectorAll('.card-title, *')].find((el) => {
                    return el.childElementCount <= 2 && el.textContent.trim() === title;
                });
                if (!heading) continue;
                const card = heading.closest('.card, [class*="card"]') || heading.parentElement;
                if (!card) continue;
                if (card.textContent.includes('Shipment Count') || card.textContent.includes('Invoice Count')) {
                    return true;
                }
                if (card.querySelector('.ag-row, table tbody tr td, [role="gridcell"]')) {
                    return true;
                }
            }
            return false;
        }""",
        timeout=120000,
    )
    await page.wait_for_timeout(1500)


EXTRACT_PANEL_JS = """
(title) => {
    const clean = (s) => (s || '').replace(/\\s+/g, ' ').trim();
    const summaryMarkers = {
        'Billing Outbound': 'shipment count',
        'Billing Inbound': 'invoice count',
    };
    const marker = summaryMarkers[title] || '';

    const headings = [...document.querySelectorAll('.card-title, *')].filter((el) => {
        return el.childElementCount <= 2 && clean(el.textContent) === title;
    });

    const agRoot = (node) => node.closest('.ag-root-wrapper') || node.closest('.ag-root') || node;

    const collectHeaderTexts = (root) => {
        const headers = [];
        const grid = agRoot(root);
        const pushHeaderRow = (row) => {
            if (!row) return;
            row.querySelectorAll('.ag-header-cell-text, .ag-header-cell-label').forEach((h) => {
                const text = clean(h.textContent).toLowerCase();
                if (text) headers.push(text);
            });
        };
        pushHeaderRow(grid.querySelector('.ag-pinned-left-header .ag-header-row'));
        pushHeaderRow(grid.querySelector('.ag-header-viewport .ag-header-row'));
        const flatHeaders = () => {
            headers.length = 0;
            grid.querySelectorAll(
                '.ag-header-cell-text, .ag-header-cell-label, thead th, [role="columnheader"]'
            ).forEach((h) => {
                const text = clean(h.textContent).toLowerCase();
                if (text) headers.push(text);
            });
        };
        if (!headers.length) {
            flatHeaders();
        }
        return headers;
    };

    const collectRowCells = (row) => {
        const cells = [];
        const grid = agRoot(row);
        const rowIndex = row.getAttribute('row-index');
        if (grid && rowIndex !== null && rowIndex !== '') {
            const pinnedRow = grid.querySelector(
                `.ag-pinned-left-cols-container .ag-row[row-index="${rowIndex}"]`
            );
            if (pinnedRow) {
                pinnedRow.querySelectorAll('.ag-cell, [role="gridcell"]').forEach((c) => {
                    cells.push(clean(c.textContent));
                });
            }
        }
        row.querySelectorAll('td, .ag-cell, [role="gridcell"], .p-datatable-cell').forEach((c) => {
            cells.push(clean(c.textContent));
        });
        return cells;
    };

    const extractGrid = (root) => {
        let headers = collectHeaderTexts(root);
        if (!headers.length) return null;
        if (marker && !headers.some((h) => h.includes(marker))) {
            const grid = agRoot(root);
            const retry = [];
            grid.querySelectorAll(
                '.ag-header-cell-text, .ag-header-cell-label, thead th, [role="columnheader"]'
            ).forEach((h) => {
                const text = clean(h.textContent).toLowerCase();
                if (text) retry.push(text);
            });
            if (retry.some((h) => h.includes(marker))) {
                headers = retry;
            } else {
                return null;
            }
        }

        const rowSelectors = [
            '.ag-center-cols-container .ag-row',
            '.ag-body-viewport .ag-row',
            '.ag-row',
            'table tbody tr',
            '.p-datatable-tbody tr',
            '.dx-datagrid-rowsview .dx-data-row',
        ];
        let rowEls = [];
        for (const sel of rowSelectors) {
            rowEls = [...root.querySelectorAll(sel)].filter((row) => {
                if (row.classList.contains('ag-header-row')) return false;
                const cells = row.querySelectorAll(
                    'td, .ag-cell, [role="gridcell"], .p-datatable-cell'
                );
                return cells.length > 0;
            });
            if (rowEls.length > 0) break;
        }
        if (!rowEls.length) return null;

        const rows = rowEls.map((row) => collectRowCells(row)).filter((r) => r.some((v) => v));

        if (!rows.length) return null;
        return { headers, rows };
    };

    const findSummaryInNode = (node) => {
        const roots = node.querySelectorAll(
            '.ag-root-wrapper, .ag-root, table, .p-datatable, .dx-datagrid'
        );
        for (const root of roots) {
            const data = extractGrid(root);
            if (data) return data;
        }
        return extractGrid(node);
    };

    for (const heading of headings) {
        let node = heading;
        for (let depth = 0; depth < 12; depth++) {
            node = node.parentElement;
            if (!node) break;
            const data = findSummaryInNode(node);
            if (data) return data;
        }
    }
    return null;
}
"""


async def extract_panel_data(page, section_title):
    """Extract headers + rows from a billing panel using in-page JavaScript."""
    data = await page.evaluate(EXTRACT_PANEL_JS, section_title)
    if not data:
        return [], []
    return data.get("headers", []), data.get("rows", [])


async def get_panel_rows(page, section_title):
    """Return list of cell-text lists for each data row in a billing panel."""
    _headers, rows = await extract_panel_data(page, section_title)
    return rows


async def get_panel_headers(page, section_title):
    """Return normalized header names for a billing panel."""
    headers, _ = await extract_panel_data(page, section_title)
    return headers


def row_value(row, *name_parts):
    """Return the first numeric value whose header contains any of name_parts."""
    for key, val in row.items():
        for part in name_parts:
            if part in key:
                return parse_number(val)
    return 0


def col_value(values, idx):
    """Return parsed number at index, or 0 if out of range."""
    if 0 <= idx < len(values):
        return parse_number(values[idx])
    return 0


def map_outbound_row(headers, values):
    """Map Billing Outbound summary row to Excel outbound columns.

    Website column order from Shipment Count:
      0 Shipment Count -> M
      1 Order Count -> N
      2 Order Line Count -> O
      3 Pallet Count -> P (LPN)
      4 Full Pallet Cnt -> Q (Units)
      5 Case Pick Cs Cnt -> R
      6 Layer Pick Cs Cnt (skip)
      7 Total Cases -> S
    """
    headers = [normalize_header(h) for h in headers]

    ship_idx = next((i for i, h in enumerate(headers) if "shipment count" in h), None)
    if ship_idx is None:
        return None

    date_val = None
    for i, h in enumerate(headers):
        if "extract date" in h or (i < ship_idx and "date" in h):
            date_val = parse_date(values[i] if i < len(values) else "")
            if date_val:
                break
    if not date_val and values:
        date_val = parse_date(values[0])
    if not date_val:
        return None

    return {
        "date": date_val,
        "shipment_count": col_value(values, ship_idx + 0),
        "order_count": col_value(values, ship_idx + 1),
        "order_line_count": col_value(values, ship_idx + 2),
        "lpn": col_value(values, ship_idx + 3),
        "units": col_value(values, ship_idx + 4),
        "loose": col_value(values, ship_idx + 5),
        "total_cases": col_value(values, ship_idx + 7),
    }


def map_inbound_row(headers, values):
    """Map Billing Inbound summary row: Invoice Count, Pallet Count, Received Qty."""
    headers = [normalize_header(h) for h in headers]
    row = dict(zip(headers, values))
    date_val = parse_date(row.get("extract date", values[0] if values else ""))

    if not date_val or "invoice count" not in row:
        return None

    return {
        "date": date_val,
        "invoice_count": row_value(row, "invoice count"),
        "pallet_count": row_value(row, "pallet count"),
        "received_qty": row_value(row, "received qty"),
    }


async def scrape_billing_data(page, from_dt, to_dt):
    """Set filters, submit, and extract inbound/outbound billing data."""
    api_payloads = []

    async def capture_api(response):
        if response.request.resource_type not in ("xhr", "fetch"):
            return
        try:
            body = await response.json()
            api_payloads.append(body)
        except Exception:
            pass

    page.on("response", capture_api)

    await navigate_to_billing(page)
    await select_client_snacks(page)
    await set_date_field(page, 0, from_dt)
    await set_date_field(page, 1, to_dt)

    print("  Clicking Submit...")
    await scroll_to_filters(page)
    await page.get_by_role("button", name="Submit").click()
    await page.wait_for_load_state("networkidle")
    await wait_for_billing_data(page)

    print("\nExtracting Outbound data...")
    out_headers = await get_panel_headers(page, "Billing Outbound")
    out_rows_raw = await get_panel_rows(page, "Billing Outbound")
    print(f"  Outbound headers: {out_headers}")
    print(f"  Found {len(out_rows_raw)} outbound row(s)")
    if out_rows_raw:
        print(f"  Sample outbound row: {out_rows_raw[0]}")

    print("Extracting Inbound data...")
    in_headers = await get_panel_headers(page, "Billing Inbound")
    in_rows_raw = await get_panel_rows(page, "Billing Inbound")
    print(f"  Inbound headers: {in_headers}")
    print(f"  Found {len(in_rows_raw)} inbound row(s)")
    if in_rows_raw:
        print(f"  Sample inbound row: {in_rows_raw[0]}")

    if not out_rows_raw and not in_rows_raw:
        await save_debug_screenshot(page, "debug_scrape_failure.png")
        raise RuntimeError(
            "Tables loaded but no rows were extracted. "
            "See debug_scrape_failure.png in the project folder."
        )

    outbound_by_date = {}
    for values in out_rows_raw:
        mapped = map_outbound_row(out_headers, values)
        if mapped:
            outbound_by_date[mapped["date"]] = mapped
            print(
                f"    Outbound {mapped['date']}: ship={mapped['shipment_count']}, "
                f"ord={mapped['order_count']}, lines={mapped['order_line_count']}, "
                f"lpn={mapped['lpn']}, units={mapped['units']}, "
                f"loose={mapped['loose']}, cases={mapped['total_cases']}"
            )

    inbound_by_date = {}
    for values in in_rows_raw:
        mapped = map_inbound_row(in_headers, values)
        if mapped:
            inbound_by_date[mapped["date"]] = mapped
            print(f"    Inbound {mapped['date']}: invoices={mapped['invoice_count']}, qty={mapped['received_qty']}")

    all_dates = set(outbound_by_date) | set(inbound_by_date)
    results = []
    for d in sorted(all_dates):
        ob = outbound_by_date.get(d, {})
        ib = inbound_by_date.get(d, {})
        results.append({
            "date": d,
            "inbound_invoice": ib.get("invoice_count", 0),
            "inbound_pallet": ib.get("pallet_count", 0),
            "inbound_received": ib.get("received_qty", 0),
            "out_ship": ob.get("shipment_count", 0),
            "out_ord": ob.get("order_count", 0),
            "out_lines": ob.get("order_line_count", 0),
            "out_lpn": ob.get("lpn", 0),
            "out_units": ob.get("units", 0),
            "out_loose": ob.get("loose", 0),
            "out_cases": ob.get("total_cases", 0),
        })

    return results


# ─── MAIN ─────────────────────────────────────────────────────────────────────

async def main():
    if not EXCEL_PATH.exists():
        print(f"Excel file not found: {EXCEL_PATH}")
        sys.exit(1)

    from_dt, to_dt = get_date_range()

    print(f"\nScraping {from_dt.strftime('%m/%d/%Y')} -> {to_dt.strftime('%m/%d/%Y')} ...")

    rows_data = []
    stop_keepalive = asyncio.Event()

    async with async_playwright() as p:
        context = await create_browser_context(p)
        page = context.pages[0] if context.pages else await context.new_page()
        keepalive_task = asyncio.create_task(keep_session_alive(page, stop_keepalive))

        try:
            print("\n[1/4] Checking session...")
            await require_authenticated(page, context)

            print("[4/4] Scraping billing data...")
            rows_data = await scrape_billing_data(page, from_dt, to_dt)
            await save_session(context)

        except PlaywrightTimeout as exc:
            print(f"\nTimeout error: {exc}")
            await save_debug_screenshot(page, "debug_timeout.png")
        except Exception as exc:
            print(f"\nError during scraping: {exc}")
            await save_debug_screenshot(page, "debug_error.png")
            raise
        finally:
            stop_keepalive.set()
            keepalive_task.cancel()
            try:
                await keepalive_task
            except asyncio.CancelledError:
                pass
            await save_session(context)
            await context.close()

    if not rows_data:
        print("\nNo data scraped. Check login, date range, and that SNACKS data exists.")
        sys.exit(1)

    print(f"\nWriting {len(rows_data)} row(s) to Excel...")
    write_to_excel(EXCEL_PATH, OUTPUT_PATH, rows_data)


if __name__ == "__main__":
    asyncio.run(main())
