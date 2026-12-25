# -*- coding: utf-8 -*-
"""조사용(2026-12-23): 대진메탈 급여자료입력 12월 화면의 버튼·메뉴·기능 목록(누르는 것은 조회·기능 펼침뿐)."""
import sys, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import open_screen
from wehago_payroll_check_axtax import CDP
OUT = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [g for g in c.pages if "wehago.com/#/main" in g.url][0]
    sa, why = open_screen(c, main, "7278103528", "대진메탈")
    if not sa: sys.exit(why)
    try:
        print("버튼:", sorted({t.strip() for t in sa.locator("button:visible").all_inner_texts() if t.strip()}))
        print("메뉴:", sa.evaluate("""() => [...document.querySelectorAll('a[id]')].filter(a => /^(SW|menu)/.test(a.id)).map(a => a.id + ' ' + a.innerText.trim().replace(/\\s+/g,' ').slice(0,30))"""))
        sa.locator("button#collect").click(); sa.wait_for_timeout(1200)
        print("기능:", [t.strip().replace("\n", " ") for t in sa.locator("li:visible").all_inner_texts()][-40:])
        sa.screenshot(path=os.path.join(OUT, "기능.png"))
    finally: sa.close()
