import sys; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWRE0104" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    sa.locator(".icon_datefield:visible", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
    sa.screenshot(path=OUT + r"\q5.png", clip={"x": 0, "y": 150, "width": 600, "height": 400})
