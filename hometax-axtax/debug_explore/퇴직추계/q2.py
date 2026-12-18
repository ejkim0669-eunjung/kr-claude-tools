import sys; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWRE0104" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    lab = sa.get_by_text("기준년월", exact=True).first
    box = lab.locator("xpath=following::input[not(@type='hidden')][1]")
    print(box.count(), box.evaluate("e=>e.outerHTML")[:300], box.input_value())
