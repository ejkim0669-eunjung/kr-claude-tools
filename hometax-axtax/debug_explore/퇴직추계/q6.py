import sys; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWRE0104" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    sa.get_by_text("12월", exact=True).filter(visible=True).first.click(); sa.wait_for_timeout(800)
    sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(6000)
    if is_login(sa): raise SystemExit("로그인")
    sa.screenshot(path=OUT + r"\q6.png")
    print(sa.locator("canvas:visible").count(), "canvas")
