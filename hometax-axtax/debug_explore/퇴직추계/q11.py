"""SWSA0105 '사원별' 탭 → 조회, 응답 저장·캡처 (읽기만)."""
import sys; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWSA0105" in x.url][0]
    if is_login(sa): raise SystemExit("로그인")
    got = []
    sa.on("response", lambda r: got.append(r))
    sa.get_by_text("사원별", exact=True).filter(visible=True).first.click(); sa.wait_for_timeout(3000)
    sa.screenshot(path=OUT + r"\q11a.png")
    for i, r in enumerate(got):
        if "smarta/sw" in r.url.lower():
            print(i, r.url[:140])
            try: open(OUT + rf"\s{i}.json", "w", encoding="utf-8").write(r.text())
            except Exception as e: print(e)
