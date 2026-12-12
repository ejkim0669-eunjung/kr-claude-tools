# -*- coding: utf-8 -*-
"""아리씨엠 SmartA 탭(급여·회계)을 열어 둔다 (위하고 메인 탭이 2개라 firm_tab 이 멈추는 것을 피하려고).
탭이 있으면 firm_tab 은 메인 탭을 보지 않는다. 작업이 끝나면 탭을 닫는다.
사용: python -I debug_explore\\arisem_open_pay_tab.py [급여] [회계]   (기본 둘 다)"""
import sys
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_research_salary_axtax as rs
from wehago_card_cash_match_axtax import pick_quick
from playwright.sync_api import sync_playwright

rs.FIRM = "아리씨엠"
KINDS = {"급여": "humanresource", "회계": "account"}
WANT = sys.argv[1:] or list(KINDS)

with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    for label in WANT:
        kind = KINDS[label]
        have = [x for x in c.pages if f"smarta.wehago.com/#/smarta/{kind}" in x.url
                and rs.FIRM in x.locator("body").inner_text()[:3000]]
        if have:
            print(f"[{label} 이미 있음] {have[0].title()}")
            continue
        mains = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if not mains:
            raise SystemExit("위하고 메인 탭 없음")
        main = mains[0]
        if rs.is_login(main):
            raise SystemExit("위하고 로그인 화면 — 사람이 로그인")
        box = main.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
        box.fill(rs.biz_no()); box.press("Enter"); main.wait_for_timeout(3000)
        btns = pick_quick(main, label, rs.FIRM)
        if btns.count() != 1:
            raise SystemExit(f"{label} 검색 결과 버튼 {btns.count()}개 — 사람 확인")
        with c.expect_page(timeout=90000) as np:
            btns.first.click()
        sa = np.value
        sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
        if rs.is_login(sa):
            raise SystemExit("SmartA 가 로그인 화면")
        for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
            b.click()
        print(f"[{label} 열어 둠] {sa.title()}")
