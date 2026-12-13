"""열린 SmartA 전체메뉴에서 메뉴 하나 열고 화면·버튼·탭 보기 (읽기만). 인자: 메뉴글씨 그림파일"""
import os, sys, re; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from playwright.sync_api import sync_playwright
from axtax_common import CDP
mask = lambda t: re.sub(r"\d", "9", t)
name, shot = sys.argv[1], sys.argv[2]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "smarta.wehago.com" in x.url][-1]
    before = len(ctx.pages)
    sa.get_by_text(name, exact=True).first.click(); sa.wait_for_timeout(6000)
    pg = ctx.pages[-1] if len(ctx.pages) > before else sa
    print("새탭" if pg is not sa else "같은탭", pg.url)
    for b in pg.locator("button:visible, li[role=tab]:visible, a[role=tab]:visible, .tab_wrap li:visible").all():
        t = b.inner_text().strip()
        if t and len(t) < 25: print("el", mask(t), b.get_attribute("id"))
    pg.screenshot(path=shot)
