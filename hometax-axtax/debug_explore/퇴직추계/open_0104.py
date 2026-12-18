"""열린 급여 SmartA 탭에서 SWRE0104 퇴직급여추계액명세서 열고 화면 캡처 (읽기만)."""
import sys; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "smarta.wehago.com" in x.url]
    if len(sa) != 1: raise SystemExit(f"SmartA 탭 {len(sa)}개")
    sa = sa[0]; sa.bring_to_front()
    if is_login(sa): raise SystemExit("로그인 화면")
    if "SWRE0104" not in sa.url:
        link = sa.locator("a#SWRE0104")
        if not link.filter(visible=True).count():
            sa.locator("a#menu_2").first.click(); sa.wait_for_timeout(1200)
        link.filter(visible=True).first.click(); sa.wait_for_timeout(6000)
    print("URL", sa.url)
    sa.screenshot(path=OUT + r"\0104.png")
    for b in sa.locator("button:visible").all():
        t = b.inner_text().strip()
        if t: print("BTN", t.replace("\n", " ")[:30])
    for i in sa.locator("input:visible").all():
        print("IN", i.get_attribute("type"), i.get_attribute("placeholder"), (i.input_value() or "")[:20])
