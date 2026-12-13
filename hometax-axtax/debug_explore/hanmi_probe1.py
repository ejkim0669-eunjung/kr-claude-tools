"""한미식품 검색 결과 줄 보기 (읽기만). 사업자번호는 가림."""
import os, sys, re; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from playwright.sync_api import sync_playwright
from axtax_common import CDP, wehago_main
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    m = wehago_main(ctx)
    box = m.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
    box.fill("한미식품"); box.press("Enter"); m.wait_for_timeout(3000)
    btns = m.locator("button.btn_quick:visible", has_text="회계")
    print("회계 버튼", btns.count())
    for i in range(btns.count()):
        row = btns.nth(i).locator("xpath=ancestor::li[1]")
        t = row.inner_text() if row.count() else btns.nth(i).locator("xpath=../..").inner_text()
        print(i, re.sub(r"\d", "9", " | ".join(t.split())) [:200])
