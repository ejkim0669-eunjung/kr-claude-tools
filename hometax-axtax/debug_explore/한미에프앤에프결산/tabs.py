import sys; sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    for x in c.pages:
        t=x.locator("body").inner_text()[:3000] if "smarta" in x.url else ""
        print(x.url[:90], "| 한미" if "한미에프" in t else "", "| 2026기" if "2026.01.01" in t else "")
