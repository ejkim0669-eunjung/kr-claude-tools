import sys; sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
code = sys.argv[1]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "SABK0103" in x.url and "피티솔루션" in x.title()]; assert len(sa) == 1; sa = sa[0]
    d = sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").filter(has_text="신용카드사"); assert d.count() == 1
    d.locator(".fake_inputbox:visible").first.click(timeout=5000); sa.wait_for_timeout(800)
    a = sa.evaluate("()=>{const e=document.activeElement;return [e.tagName,e.className,e.type]}"); print(a); assert a[0] == "INPUT" and a[2] == "text"
    sa.keyboard.type(code, delay=150); sa.wait_for_timeout(2500); sa.screenshot(path="카드창.png", clip={"x": 500, "y": 250, "width": 900, "height": 560})
    print(d.inner_text()[:500])
