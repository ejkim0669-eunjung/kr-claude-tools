"""열려 있는 SmartA 탭에서 전체메뉴→menu_1 → 카드·버튼 보기 (읽기만). 숫자 가림."""
import os, sys, re; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from playwright.sync_api import sync_playwright
from axtax_common import CDP
mask = lambda t: re.sub(r"\d", "9", t)
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "smarta.wehago.com" in x.url][-1]
    if sa.locator("a.data_svc_card").count() == 0:
        sa.locator("button#allmenu").click(); sa.wait_for_timeout(1500)
        sa.locator("a#menu_1").click(); sa.wait_for_timeout(6000)
    print("url", sa.url, "cards", sa.locator("a.data_svc_card").count())
    for c in sa.locator("a.data_svc_card").all(): print("card", mask(" ".join(c.inner_text().split()))[:90])
    for b in sa.locator("button:visible").all():
        t = b.inner_text().strip()
        if t and len(t) < 20: print("btn", mask(t), b.get_attribute("id"))
