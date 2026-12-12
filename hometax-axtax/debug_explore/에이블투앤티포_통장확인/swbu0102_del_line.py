# 에이블 SWBU0102 M월 → 소득자 코드 줄 선택 → 오른쪽 지급내역 중 금액 맞는 줄 F5 삭제. ★쓰기. 사용: python -I swbu0102_del_line.py 7 0000000057 153000
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP
from wehago_paystmt_sheet_axtax import open_screen
import dohwa_payroll_check_axtax as dc
D = ".WSC_LUXDraggableDialog:visible, .WSC_LUXDialog:visible"
dc.MARK.setdefault("SWBU0102", "사업소득자료입력")
m, code, pay = int(sys.argv[1]), sys.argv[2], int(sys.argv[3])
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
        def step(act):
            try:
                with sa.expect_response(lambda r: "swbu0102/sub/detail" in r.url, timeout=5000) as dr:
                    act()
            except Exception:
                return False
            sa.wait_for_timeout(500); cur[0] = re.search(r"cd_buemp=(\d+)", dr.value.url).group(1); cur[1] = dr.value.json().get("right_down", []); return True
        step(lambda: sa.mouse.click(230 / dpr, 318 / dpr))
        for _ in range(15):
            if cur[0] == code or not step(lambda: sa.keyboard.press("ArrowUp")): break
        for _ in range(15):
            if cur[0] == code or not step(lambda: sa.keyboard.press("ArrowDown")): break
        if cur[0] != code: sys.exit(f"{code} 줄 못 찾음")
        k = [i for i, x in enumerate(cur[1]) if round(x["am_pay"]) == pay]
        if len(k) != 1: sys.exit(f"금액 맞는 지급줄 {len(k)}개 — 멈춤")
        sa.mouse.click(915 / dpr, (530 + 35 * k[0]) / dpr); sa.wait_for_timeout(1000)
        r = sa.evaluate("()=>{const g=Grids.getActiveGrid();return g.getDataProvider().getJsonRow(g.getCurrent().dataRow)}")
        if round(float(r.get("am_pay") or 0)) != pay: sys.exit("선택 줄 금액 다름 — 멈춤")
        sa.keyboard.press("F5"); sa.wait_for_timeout(1500)
        t = sa.locator(D).all_inner_texts()
        if len(t) != 1 or "삭제하시겠습니까" not in t[0]: sys.exit(f"창 {t} — 멈춤")
        sa.locator(D).get_by_role("button", name="확인").click(); sa.wait_for_timeout(2500)
        print("삭제함. 남은 창", sa.locator(D).all_inner_texts())
    finally:
        sa.close()
