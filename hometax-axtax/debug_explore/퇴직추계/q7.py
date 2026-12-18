import sys; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWRE0104" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    c = sa.locator("canvas:visible").first.bounding_box()
    sa.mouse.move(c["x"] + c["width"] / 2, c["y"] + c["height"] / 2)
    sa.mouse.wheel(0, 2000); sa.wait_for_timeout(1000)
    sa.screenshot(path=OUT + r"\아이러브안과_퇴직급여추계액_2026-12_아래.png")
