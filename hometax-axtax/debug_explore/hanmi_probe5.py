"""열린 SmartA 에서 위쪽 메뉴검색칸으로 화면 열고 찍기 (읽기만). 인자: 메뉴글씨 그림파일"""
import os, sys, re; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from playwright.sync_api import sync_playwright
from axtax_common import CDP
mask = lambda t: re.sub(r"\d", "9", t)
name, shot = sys.argv[1], sys.argv[2]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in ctx.pages if "smarta.wehago.com" in x.url][-1]
    c = sa.get_by_role("button", name="취소", exact=True)
    if c.locator("visible=true").count(): c.locator("visible=true").first.click(); sa.wait_for_timeout(500)
    box = sa.get_by_placeholder(re.compile("메뉴명을 입력"))
    box.click(); box.fill(name); sa.wait_for_timeout(1500)
    opts = sa.get_by_text(name, exact=True).locator("visible=true")
    print("후보", opts.count())
    opts.last.click(); sa.wait_for_timeout(6000)
    print(sa.url.split("?")[0])
    sa.screenshot(path=shot)
