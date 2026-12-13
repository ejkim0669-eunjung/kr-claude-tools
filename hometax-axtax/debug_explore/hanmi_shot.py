"""열린 SmartA 탭 화면 찍기 (scratchpad) + allmenu 개수."""
import os, sys; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from playwright.sync_api import sync_playwright
from axtax_common import CDP
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "smarta.wehago.com" in x.url][-1]
    print(sa.url, "allmenu", sa.locator("#allmenu").count(), "menu_1", sa.locator("#menu_1").count(), "cards", sa.locator("a.data_svc_card").count())
    sa.screenshot(path=sys.argv[1])
