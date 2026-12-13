"""SmartA '전체메뉴' 버튼 눌러 펼치기 (읽기만)."""
import os, sys; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from playwright.sync_api import sync_playwright
from axtax_common import CDP
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "smarta.wehago.com" in x.url][-1]
    if not sa.get_by_text("전표전송현황", exact=True).locator("visible=true").count():
        sa.get_by_role("button", name="전체메뉴").locator("visible=true").first.click(); sa.wait_for_timeout(2000)
    print("전표전송현황 보임", sa.get_by_text("전표전송현황", exact=True).locator("visible=true").count())
