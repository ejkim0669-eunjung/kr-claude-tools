# -*- coding: utf-8 -*-
"""조사용(읽기만): 도화기술 회계 SmartA 열기 → 메뉴 ID 목록 → 일반전표입력 화면 열고 사진 + 오가는 GET 주소.
조회 말고 아무것도 안 누름."""
import sys, os, re, json
import openpyxl
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(os.path.dirname(HERE)))
from wehago_payroll_check_axtax import CDP, LIST
from wehago_paystmt_sheet_axtax import norm, is_login

sys.stdout.reconfigure(encoding="utf-8")
FIRM = "도화기술"
biz = sorted({re.sub(r"\D", "", str(r[3] or "")) for r in openpyxl.load_workbook(LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True)
              if FIRM in norm(r[2] or "")})
assert len(biz) == 1 and len(biz[0]) == 10, biz
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = next((x for x in c.pages if "smarta" in x.url and "/account" in x.url and FIRM in x.locator("body").inner_text()[:3000]), None)
    if not sa:
        main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
        if is_login(main):
            raise SystemExit("로그인 화면")
        box = main.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
        box.fill(biz[0]); box.press("Enter"); main.wait_for_timeout(3000)
        btns = main.locator("button.btn_quick:visible", has_text="회계")
        if btns.count() != 1:
            raise SystemExit(f"회계 버튼 {btns.count()}개")
        with c.expect_page(timeout=60000) as np:
            btns.first.click()
        sa = np.value
        sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(8000)
    print("URL", sa.url[:120])
    promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
    if promo.count():
        promo.first.click(); sa.wait_for_timeout(800)
    for i in range(1, 10):
        mb = sa.locator(f"a#menu_{i}")
        if mb.count():
            mb.first.click(); sa.wait_for_timeout(1000)
            links = sa.evaluate("() => [...document.querySelectorAll('a.text_link')].filter(a => a.offsetParent).map(a => a.id + ' ' + a.innerText.trim())")
            print(f"menu_{i}:", links)
    sa.screenshot(path=os.path.join(HERE, "gl_menu.png"))
