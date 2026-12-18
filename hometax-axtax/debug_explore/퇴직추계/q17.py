"""2025 SWSA0105 사원별: 목록 내려 Code 103 줄 클릭 → detail 저장 (읽기만)."""
import sys, json; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
S = 1.25
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWSA0105" in x.url and "yminsa=2025" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    sa.mouse.move(260 / S, 600 / S); sa.mouse.wheel(0, 1500); sa.wait_for_timeout(1200)
    sa.screenshot(path=OUT + r"\q17.png", clip={"x": 0, "y": 230, "width": 420, "height": 500})
