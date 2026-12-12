# 귀속 11월 11/05 줄 조회 → 상단 '지급일자' 버튼 → 뜬 창 글자·사진만, 아무것도 확인 안 하고 탭 닫음 (읽기만)
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import open_screen, paydays
from wehago_payroll_check_axtax import CDP
D = ".WSC_LUXDraggableDialog:visible, .WSC_LUXDialog:visible"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "태이재", "태이재")
    if not sa: sys.exit(why)
    try:
        d, days = paydays(sa, 2026, 11)
        dpr = sa.evaluate("devicePixelRatio"); box = d.locator("canvas").first.bounding_box()
        sa.mouse.click(box["x"] + 60, box["y"] + (35 + 35 * 0.5) / dpr); sa.wait_for_timeout(500)
        d.locator("button.SAOverConfirm", has_text="확인").click(); sa.wait_for_timeout(2500)
        sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(2500)
        print("조건:", [g.strip() for g in sa.locator("span.fakeinput:visible").all_inner_texts()[:3]])
        sa.get_by_role("button", name="지급일자", exact=True).click(); sa.wait_for_timeout(2500)
        print("창:", [t[:500].replace("\n", " / ") for t in sa.locator(D).all_inner_texts()])
        # 바꾼 것 없는 급여입력 화면이라 '저장 후 [지급일자] 실행' 확인은 화면 옮김뿐
        sa.locator(D).filter(has_text="지급일자]를 실행").get_by_role("button", name="확인").click(); sa.wait_for_timeout(5000)
        print("주소:", sa.url.split("?")[0][-40:], "/ 제목·글:", sa.evaluate("document.body.innerText")[:600].replace("\n", " | "))
        sa.screenshot(path=os.path.join(os.path.dirname(os.path.abspath(__file__)), "지급일자버튼.png"))
    finally:
        sa.close()
