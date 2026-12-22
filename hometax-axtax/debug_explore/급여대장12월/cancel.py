import sys
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "SWSM0301" in x.url][0]
    d = sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").filter(has_text="급여자료입력 반영")
    d.get_by_role("button", name="취소", exact=True).click(); sa.wait_for_timeout(1000)
    print("남은 창", sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").count())
    sa.close()
