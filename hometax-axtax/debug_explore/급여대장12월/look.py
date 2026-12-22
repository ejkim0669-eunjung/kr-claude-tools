import sys; sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    for x in c.pages: print(x.url[:80])
    m = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    print("mainDialog2:", m.locator("button.mainDialog2__close:visible").count(), "dialogs:", m.locator("[class*=ialog]:visible").count())
    m.screenshot(path=r"C:\hometax-axtax\debug_explore\급여대장12월\main.png")
