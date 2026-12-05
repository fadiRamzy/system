"""Smoke test of the deployed site (no password needed): the page loads, the
password screen is shown, the app stays hidden, a wrong password is rejected,
and no script errors occur. Usage: python3 tests/live_smoke.py <url>"""
import asyncio, sys
from playwright.async_api import async_playwright

async def main(url):
    async with async_playwright() as p:
        b = await p.chromium.launch()
        pg = await b.new_page()
        errs = []
        pg.on('pageerror', lambda e: errs.append(str(e)))
        await pg.goto(url, wait_until='networkidle')
        await pg.wait_for_selector('#gate-pw', timeout=30000)
        ok = [await pg.is_visible('#gate-pw'), not await pg.is_visible('#app')]
        await pg.fill('#gate-pw', '0000')
        await pg.click('.gate-card button')
        await pg.wait_for_selector('.gate-err:not([hidden])', timeout=30000)
        ok.append(not await pg.is_visible('#app'))
        model = await pg.evaluate("fetch('model.json').then(r => r.json()).then(m => m.sheets.length)")
        ok.append(model == 14)
        print('url', pg.url, 'checks', ok, 'errors', errs)
        await b.close()
        sys.exit(0 if all(ok) and not errs else 1)

asyncio.run(main(sys.argv[1]))
