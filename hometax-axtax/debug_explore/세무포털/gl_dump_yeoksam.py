# 세무법인 역삼 (미수금정리용) 일반전표 기간 첫날~오늘 읽어 json 저장(읽기만) — 세무포털 CMS 입금 이전 작업분 파악 2026-12-08
import sys, json, collections, datetime
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "세무법인역삼"   # 명단 상호를 norm 한 것(사업자번호 찾기용)


def firm_tab(c, kind):
    """SmartA 머리에 사무소 이름 '세무법인 역삼'이 다른 회사 탭에도 보여서 W.firm_tab(본문 글자) 대신 탭 제목으로 고름."""
    tabs = [x for x in c.pages if f"smarta.wehago.com/#/smarta/{kind}" in x.url and (("미수금정리" in x.title()) if KIND == "미수금정리용" else x.title().endswith(" - 세무법인 역삼"))]
    if len(tabs) == 1:
        return tabs[0], False
    if tabs:
        raise W.Stop(f"역삼 탭 {len(tabs)}개")
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
    if len(main) != 1 or W.is_login(main[0]):
        raise W.Stop("위하고 메인 탭 없음/로그인 화면")
    main = main[0]
    box = main.get_by_placeholder("회사명, 사업자등록번호, 대표자명으로 검색하세요.")
    box.fill(W.biz_no()); box.press("Enter"); main.wait_for_timeout(3000)
    from wehago_card_cash_match_axtax import pick_quick
    btns = pick_quick(main, "회계", KIND)   # 같은 번호 회사 3개(본점·미수금정리용·본지점통합) 중
    if btns.count() != 1:
        raise W.Stop(f"회계 버튼 {btns.count()}개")
    with c.expect_page(timeout=90000) as np:
        btns.first.click()
    sa = np.value; sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(8000)
    if W.is_login(sa):
        raise W.Stop("로그인 화면")
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click()
    return sa, True


W.firm_tab = firm_tab
KIND = sys.argv[3] if len(sys.argv) > 3 else "미수금정리용"   # 카드 글자: 미수금정리용 | 본점
START = sys.argv[1] if len(sys.argv) > 1 else "0101"
OUTF = r"C:\hometax-axtax\debug_explore\세무포털\일반전표_세무법인역삼.json".replace(".json", "_" + KIND + ("" if START == "0701" else "_" + START) + ".json")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    rows = W.show_period(sa, START, sys.argv[2] if len(sys.argv) > 2 else f"{datetime.date.today():%m%d}")
    json.dump(rows, open(OUTF, "w", encoding="utf-8"), ensure_ascii=False)
    print("일반전표", len(rows), "날짜", rows[0].get("da_date") if rows else None, rows[-1].get("da_date") if rows else None)
    print("제목", sa.title()); print("칸", sorted(rows[0].keys()) if rows else None)
