"""Discover Billing Numbers URL and menu DOM structure."""
import asyncio
from pathlib import Path
from playwright.async_api import async_playwright

SCRIPT_DIR = Path(__file__).resolve().parent
BROWSER_DATA = SCRIPT_DIR / ".browser_data_copy"
if not BROWSER_DATA.exists():
    BROWSER_DATA = SCRIPT_DIR / ".browser_data"

CANDIDATES = [
    "/views/billingnumbers",
    "/views/BillingNumbers",
    "/views/billing-numbers",
    "/views/inventory/billingnumbers",
    "/views/inventory/billing-numbers",
    "/views/Inventory/BillingNumbers",
]


async def main():
    async with async_playwright() as p:
        ctx = await p.chromium.launch_persistent_context(
            str(BROWSER_DATA), headless=True, viewport={"width": 1400, "height": 900}
        )
        page = ctx.pages[0] if ctx.pages else await ctx.new_page()
        base = "https://kelloggs.mgptoolbox.com"

        await page.goto(f"{base}/views/homepage", wait_until="networkidle", timeout=60000)
        print("Home URL:", page.url)
        if "login" in page.url:
            print("NOT LOGGED IN")
            await ctx.close()
            return

        for path in CANDIDATES:
            url = base + path
            try:
                await page.goto(url, wait_until="domcontentloaded", timeout=15000)
                ok = await page.get_by_role("button", name="Submit").count() > 0
                print(f"{path} -> {page.url} submit={ok}")
            except Exception as exc:
                print(f"{path} -> FAIL {exc}")

        await page.goto(f"{base}/views/homepage", wait_until="networkidle")
        await page.get_by_text("Quick Links", exact=True).first.click()
        await page.wait_for_timeout(2000)

        info = await page.evaluate("""
        () => {
            const out = { inventory: [], billing: [], menuHtml: '' };
            const search = document.querySelector('input[placeholder*="Search"], input[placeholder*="search"]');
            const menu = search ? search.closest('div')?.parentElement : null;
            if (menu) out.menuHtml = menu.innerHTML.slice(0, 1500);

            for (const el of document.querySelectorAll('a, button, div, span, li')) {
                const t = (el.textContent || '').replace(/\\s+/g, ' ').trim();
                if (t === 'Inventory') out.inventory.push({
                    tag: el.tagName,
                    className: el.className,
                    visible: el.offsetParent !== null,
                    html: el.outerHTML.slice(0, 200),
                });
                if (t === 'Billing Numbers') out.billing.push({
                    tag: el.tagName,
                    className: el.className,
                    href: el.href || null,
                    visible: el.offsetParent !== null,
                    html: el.outerHTML.slice(0, 200),
                });
            }
            return out;
        }
        """)
        print("INVENTORY elements:", len(info["inventory"]))
        for x in info["inventory"][:5]:
            print(" ", x)
        print("BILLING elements:", len(info["billing"]))
        for x in info["billing"][:5]:
            print(" ", x)

        await ctx.close()


if __name__ == "__main__":
    asyncio.run(main())
