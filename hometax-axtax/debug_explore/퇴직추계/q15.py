"""사원별 목록에서 Code 103 줄 클릭 → detail 응답 저장 (읽기만)."""
import sys, json; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
S = 1.25
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWSA0105" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    got = []
    sa.on("response", lambda r: got.append(r))
    sa.mouse.click(105 / S, 788 / S); sa.wait_for_timeout(4000)
    sa.screenshot(path=OUT + r"\q15.png")
    for i, r in enumerate(got):
        if "swsa0105" in r.url.lower():
            print(i, r.url[:90], r.request.post_data and r.request.post_data[:200])
            open(OUT + rf"\e{i}.json", "w", encoding="utf-8").write(r.text())
