"""SWSA0105 전체 2026.01~12 조회 → 응답 JSON 저장 (읽기만)."""
import sys, json; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWSA0105" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    got = []
    sa.on("response", lambda r: got.append(r))
    sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(7000)
    sa.screenshot(path=OUT + r"\q10.png")
    for i, r in enumerate(got):
        if "swsa0105" in r.url.lower():
            print(i, r.url[:160])
            try: open(OUT + rf"\r{i}.json", "w", encoding="utf-8").write(r.text())
            except Exception as e: print(e)
