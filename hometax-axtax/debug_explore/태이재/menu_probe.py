# -*- coding: utf-8 -*-
"""조사: 도화구조 SmartA 인사급여 menu_8(사업소득/기타소득) 안의 화면 이름·ID 목록만. 아무것도 안 누름(메뉴 펼침 제외)."""
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP, is_login
from wehago_paystmt_sheet_axtax import card_norm
FIRM = os.environ.get("FIRM", "도화구조")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    if is_login(main):
        sys.exit("로그인 화면")
    box = main.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
    box.fill(FIRM); box.press("Enter"); main.wait_for_timeout(3000)
    cards = main.locator("div.divtbl_bx:visible").filter(has=main.locator("button.btn_quick", has_text="급여"))
    ok = [cards.nth(i) for i in range(cards.count())
          if card_norm(re.match(r"(.*?)\s*\d{3}-", re.sub(r"\s+", " ", cards.nth(i).inner_text())).group(1)) == FIRM]
    if len(ok) != 1:
        sys.exit(f"맞는 카드 {len(ok)}개")
    with c.expect_page(timeout=20000) as np:
        ok[0].locator("button.btn_quick", has_text="급여").click()
    sa = np.value; sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
    if promo.count():
        promo.first.click(); sa.wait_for_timeout(1000)
    sa.locator("a#" + (sys.argv[2] if len(sys.argv) > 2 else "menu_8")).click(); sa.wait_for_timeout(1500)
    mid = sys.argv[1] if len(sys.argv) > 1 else None
    if not mid:
        for a in sa.locator("a.text_link:visible").all():
            print(a.get_attribute("id"), a.inner_text().strip())
    else:
        sa.locator(f"a#{mid}.text_link").click(); sa.wait_for_timeout(5000)
        for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
        sa.screenshot(path=os.path.join(os.path.dirname(os.path.abspath(__file__)), f"{mid}_처음.png"))
        print("조건:", sa.locator("span.fakeinput:visible").all_inner_texts()[:8])
        print("창:", [t[:200].replace(chr(10), " / ") for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()])
    print("탭 남김:", sa.url[:70])
