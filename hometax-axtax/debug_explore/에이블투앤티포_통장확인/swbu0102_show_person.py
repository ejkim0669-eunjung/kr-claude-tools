# 에이블 SWBU0102 M월 조회 후 그 소득자 줄을 골라 두고 화면 캡처, 탭은 열어 둠(읽기만). 사용: python -I swbu0102_show_person.py 7 0000000057
# 사용: python -I swbu0102_del_person.py 7 0000000057 look|apply
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP
from wehago_paystmt_sheet_axtax import open_screen
import dohwa_payroll_check_axtax as dc
D = ".WSC_LUXDraggableDialog:visible, .WSC_LUXDialog:visible"
dc.MARK.setdefault("SWBU0102", "사업소득자료입력")
m, code = int(sys.argv[1]), sys.argv[2]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "에이블투앤티포", "에이블투앤티포")
    if not sa: sys.exit(why)
    try:
        dc.nav(sa, "SWBU0102"); sa.wait_for_timeout(2000)
        sa.locator("div.fakebutton", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
        sa.locator("td.date_day button:visible").filter(has_text=re.compile(rf"^{m}월$")).click(); sa.wait_for_timeout(2000)
        with sa.expect_response(lambda r: "swbu0102/left1" in r.url, timeout=15000):
            sa.get_by_role("button", name="조회", exact=True).click()
        sa.wait_for_timeout(2500)
        dpr = sa.evaluate("devicePixelRatio"); cur = [None, None]
        def stp(act):
            try:
                with sa.expect_response(lambda r: "swbu0102/sub/detail" in r.url, timeout=5000) as dr:
                    act()
            except Exception:
                return False
            sa.wait_for_timeout(500); cur[0] = re.search(r"cd_buemp=(\d+)", dr.value.url).group(1); cur[1] = dr.value.json().get("right_down", []); return True
        stp(lambda: sa.mouse.click(230 / dpr, 318 / dpr))
        for _ in range(15):
            if cur[0] == code or not stp(lambda: sa.keyboard.press("ArrowUp")): break
        for _ in range(15):
            if cur[0] == code or not stp(lambda: sa.keyboard.press("ArrowDown")): break
        if cur[0] != code: sys.exit("못 찾음")
        print("지급줄", len(cur[1] or []))
        sa.bring_to_front(); sa.screenshot(path=r"C:\hometax-axtax\debug_explore\에이블투앤티포_통장확인\이영준_7월_빈줄.png")
        g = sa.evaluate("()=>{const g=Grids.getActiveGrid();return g.getDataProvider().getJsonRow(g.getCurrent().dataRow)}")
        if g.get("cd_buemp") != code: sys.exit(f"활성 그리드 줄이 {g.get('cd_buemp')} — 멈춤")
    finally:
        pass  # 사람이 보게 탭을 열어 둠
