# 에이블 SWBU0102 7월 → 김유진(000024) 줄 선택 → 오른쪽 지급내역 사진. 읽기만(줄 선택만), 탭은 열어 둠(look) 
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP
from wehago_paystmt_sheet_axtax import open_screen
import dohwa_payroll_check_axtax as dc
HERE = os.path.dirname(os.path.abspath(__file__))
dc.MARK.setdefault("SWBU0102", "사업소득자료입력")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "에이블투앤티포", "에이블투앤티포")
    if not sa: sys.exit(why)
    dc.nav(sa, "SWBU0102"); sa.wait_for_timeout(2000)
    sa.locator("div.fakebutton", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
    sa.locator("td.date_day button:visible").filter(has_text=re.compile(r"^7월$")).click(); sa.wait_for_timeout(2000)
    with sa.expect_response(lambda r: "swbu0102/left1" in r.url, timeout=15000) as rr:
        sa.get_by_role("button", name="조회", exact=True).click()
    sa.wait_for_timeout(2500)
    dpr = sa.evaluate("devicePixelRatio")
    cur = None
    def step(act):
        global cur
        try:
            with sa.expect_response(lambda r: "swbu0102/sub/detail" in r.url, timeout=5000) as dr:
                act()
        except Exception:
            return False
        sa.wait_for_timeout(500); cur = re.search(r"cd_buemp=(\d+)", dr.value.url).group(1); return True
    step(lambda: sa.mouse.click(230 / dpr, 318 / dpr))
    for _ in range(12):
        if cur == "0000000024" or not step(lambda: sa.keyboard.press("ArrowUp")): break
    for _ in range(12):
        if cur == "0000000024" or not step(lambda: sa.keyboard.press("ArrowDown")): break
    print("선택", cur)
    sa.screenshot(path=os.path.join(HERE, "SWBU0102_07_김유진.png"))
    print("버튼:", [b for b in sa.locator("button:visible").all_inner_texts() if b.strip()][:40])
