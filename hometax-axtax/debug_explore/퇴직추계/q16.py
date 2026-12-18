"""2025 기수 SmartA 탭(SWRE0104, yminsa=2025)에서 메뉴검색으로 SWSA0105 새 탭 → 사원별 → 조회 → 캡처 (읽기만)."""
import sys, json; sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from axtax_common import CDP, is_login
OUT = r"C:\hometax-axtax\debug_explore\퇴직추계"
S = 1.25
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
    t = [x for x in ctx.pages if "smarta" in x.url and "yminsa=2025" in x.url]
    if len(t) != 1: raise SystemExit(f"2025 탭 {len(t)}개")
    t = t[0]; t.bring_to_front()
    if is_login(t): raise SystemExit("로그인")
    box = t.get_by_placeholder("메뉴명을 입력해주세요.(F10)")
    box.fill("월별급상여수당지급현황"); t.wait_for_timeout(1500)
    with ctx.expect_page(timeout=20000) as np:
        t.locator("p:visible", has_text="월별급상여수당지급현황").first.locator("xpath=ancestor::a[1]").click()
    sa = np.value; sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    if is_login(sa): raise SystemExit("로그인")
    print(sa.url[:200])
    sa.get_by_text("사원별", exact=True).filter(visible=True).first.click(); sa.wait_for_timeout(2500)
    sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(6000)
    sa.screenshot(path=OUT + r"\q16.png")
