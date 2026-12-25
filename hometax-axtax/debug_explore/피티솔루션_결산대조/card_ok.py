import sys; sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "SABK0103" in x.url and "피티솔루션" in x.title()][0]
    D = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
    sa.locator("button:visible", has_text="확인(enter)").first.click(timeout=5000); sa.wait_for_timeout(1500)
    d = sa.locator(D).filter(has_text="신용카드사"); print(d.all_inner_texts()); assert d.count() == 1 and "국민은행" in d.inner_text()
    d.locator("button:visible").filter(has_text="확인").last.click(timeout=5000); sa.wait_for_timeout(3000)
    print("남은 창", [t[:200] for t in sa.locator(D).all_inner_texts()]); sa.screenshot(path="카드창.png")
