import sys; sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    x = [x for x in c.pages if "/account" in x.url and "한미에프앤에프" in x.locator("body").inner_text()[:3000]][0]
    x.locator("a#menu_5").first.click(); x.wait_for_timeout(1500)
    print(x.evaluate("()=>[...document.querySelectorAll('a.text_link[id^=SA]')].map(a=>a.id+':'+a.innerText.trim()).join(' | ')"))
