import sys; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWRE0104" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    for f in sa.frames:
        n = f.locator("input").count()
        print("FRAME", f.url[:80], n)
        for i in f.locator("input").all()[:20]:
            try: print("  IN", i.get_attribute("type"), i.get_attribute("class"), i.is_visible(), (i.input_value() or "")[:15])
            except Exception as e: print("  err", e)
