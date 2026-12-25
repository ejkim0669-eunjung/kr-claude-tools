import sys; sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "SABK0103" in x.url and "피티솔루션" in x.title()][0]
    a = sa.evaluate("()=>document.activeElement.value"); assert a == "2871", a
    sa.keyboard.press("Enter"); sa.wait_for_timeout(2500); sa.screenshot(path="카드창.png")
    print([t[:400] for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()])
