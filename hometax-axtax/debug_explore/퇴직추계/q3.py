import sys; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWRE0104" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    lab = sa.get_by_text("기준년월", exact=True).first
    bb = lab.bounding_box(); print(bb)
    #sa.mouse.click(bb["x"] + bb["width"] + 40, bb["y"] + bb["height"] / 2)
    sa.wait_for_timeout(500)
    #sa.keyboard.type("202612", delay=120); sa.wait_for_timeout(500)
    #sa.keyboard.press("Tab"); sa.wait_for_timeout(800)
    sa.screenshot(path=OUT + r"\q3.png", clip={"x": 0, "y": 150, "width": 1100, "height": 60})
