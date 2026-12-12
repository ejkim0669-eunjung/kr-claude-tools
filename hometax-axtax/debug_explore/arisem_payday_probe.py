# -*- coding: utf-8 -*-
"""아리씨엠 급여자료입력(SWSA0101) 지급일·구분 목록 (읽기만).
달마다 지급일자 창을 닫고 다음 달로 간다(창이 열려 있으면 '달력 열기'가 가려져 다음 달 조회가 안 됨).
사용: python -I debug_explore\\arisem_payday_probe.py [6 7 8 9]"""
import sys, re
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_research_salary_axtax as rs
from dohwa_payroll_check_axtax import nav, paydays
from playwright.sync_api import sync_playwright

rs.FIRM = "아리씨엠"
MONTHS = [int(x) for x in sys.argv[1:]] or [10]


def open_firm(c, kind):
    """firm_tab 과 같지만 위하고 메인 탭이 여럿이어도 첫 것을 쓴다."""
    tabs = [x for x in c.pages if f"smarta.wehago.com/#/smarta/{kind}" in x.url
            and rs.FIRM in x.locator("body").inner_text()[:3000]]
    if len(tabs) == 1:
        return tabs[0], False
    if len(tabs) > 1:
        raise rs.Stop(f"아리씨엠 {kind} 탭 {len(tabs)}개 — 하나만 두세요")
    from wehago_card_cash_match_axtax import pick_quick
    mains = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
    if not mains:
        raise rs.Stop("위하고 메인 탭 없음")
    main = mains[0]
    if rs.is_login(main):
        raise rs.Stop("위하고 로그인 화면 — 사람이 로그인")
    box = main.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
    box.fill(rs.biz_no()); box.press("Enter"); main.wait_for_timeout(3000)
    btns = pick_quick(main, {"account": "회계", "humanresource": "급여"}[kind], rs.FIRM)
    if btns.count() != 1:
        raise rs.Stop(f"검색 결과 버튼 {btns.count()}개 — 사람 확인")
    with c.expect_page(timeout=90000) as np:
        btns.first.click()
    sa = np.value
    sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    if rs.is_login(sa):
        raise rs.Stop("SmartA 가 로그인 화면")
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click()
    return sa, True


def close_win(sa, d):
    """지급일자 창을 '바꾸지 않는 쪽'으로 닫는다(확인 금지 — 조회 조건이 바뀜)."""
    names = [t.strip() for t in d.locator("button.SAOverConfirm").all_inner_texts()]
    for want in ("취소", "닫기"):
        b = d.locator("button.SAOverConfirm", has_text=want)
        if b.count():
            b.first.click(); sa.wait_for_timeout(900)
            return f"{want} 누름 (버튼들 {names})"
    b = d.locator("button[class*=close]:visible")
    if b.count():
        b.first.click(); sa.wait_for_timeout(900)
        return f"X 누름 (버튼들 {names})"
    return f"못 닫음 (버튼들 {names})"


with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa, new = open_firm(c, "humanresource")
    print(f"[급여 탭] {sa.title()}  (새로 엶: {new})")
    if not re.search(r"/SW[A-Z]{2}\d{4}\?", sa.url):
        sa.locator("a#menu_1").first.click(); sa.wait_for_timeout(1500)
        sa.locator("a#SWSA0106").first.click(); sa.wait_for_timeout(5000)
    nav(sa, "SWSA0101")
    for m in MONTHS:
        d, days = paydays(sa, 2026, m)
        if d is None:
            print(f"\n{m}월: {days}")
            continue
        print(f"\n{m}월 지급일 줄 {len(days)}개")
        for x in days:
            print("   구분 {} | 지급일 {} | 인원 {} | 지급액계 {}자리".format(
                x.get("fg_pay"),
                re.sub(r"\D", "", str(x.get("dt_pay")))[:8],
                x.get("num"),
                len(str(int(x.get("am_allowpay") or 0)))))
        if m != MONTHS[-1]:
            print(f"   [창 닫기] {close_win(sa, d)}")
