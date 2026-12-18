"""SWRE0104 Code 103 줄 칸에 값 입력 (사용자 승인 2026-12-14). 인자: 칸x(캡처px) 값"""
import sys, json; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
S = 1.25
x, val, tag = float(sys.argv[1]), sys.argv[2], sys.argv[3]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWRE0104" in x.url and "yminsa=2026" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    got = []
    sa.on("request", lambda r: got.append(r) if "api.wehago" in r.url else None)
    sa.mouse.click(x / S, 760 / S); sa.wait_for_timeout(600)
    sa.keyboard.type(val, delay=60); sa.wait_for_timeout(400)
    sa.keyboard.press("Enter"); sa.wait_for_timeout(3000)
    sa.screenshot(path=OUT + rf"\w_{tag}.png")
    for r in got: print(r.method, r.url[:100], (r.post_data or "")[:300].replace("&", " "))
