import sys; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "SWRE0104" in x.url and "yminsa=2026" in x.url]
    if len(sa) != 1: raise SystemExit(f"탭 {len(sa)}개")
    sa = sa[0]; sa.bring_to_front(); sa.wait_for_timeout(800)
    if is_login(sa): raise SystemExit("로그인")
    sa.screenshot(path=OUT + r"\w0.png")
    for b in sa.locator("button:visible, [title]:visible").all():
        t = (b.get_attribute("title") or b.inner_text() or "").strip()
        if t: print(t[:30])
