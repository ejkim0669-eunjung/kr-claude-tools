# SWBU0102 지급월 조회 → '기능' 펼쳐 항목 글자만 (읽기만, 항목은 안 누름). 사용: python -I swbu0102_menu.py 11
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP
from wehago_paystmt_sheet_axtax import open_screen
import dohwa_payroll_check_axtax as dc
HERE = os.path.dirname(os.path.abspath(__file__))
dc.MARK.setdefault("SWBU0102", "사업소득자료입력")
m = int(sys.argv[1])
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "태이재", "태이재")
    if not sa: sys.exit(why)
    try:
        dc.nav(sa, "SWBU0102")
        sa.locator("div.fakebutton", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
        sa.locator("td.date_day button:visible").filter(has_text=re.compile(rf"^{m}월$")).click(); sa.wait_for_timeout(2000)
        sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(3000)
        print("조건:", sa.locator("span.fakeinput:visible").all_inner_texts()[:2])
        print("버튼 id:", [b.get_attribute("id") for b in sa.locator("button[id]:visible").all()][:30])
        sa.locator("button#collect").click(); sa.wait_for_timeout(1500)
        print("기능 항목:", [t.strip() for t in sa.locator("li:visible").all_inner_texts() if t.strip()][:40])
        sa.screenshot(path=os.path.join(HERE, "SWBU0102_기능.png"))
    finally:
        sa.close()
