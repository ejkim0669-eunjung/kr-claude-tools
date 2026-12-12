# 에이블 SWBU0102 M월 조회 → 머리 '완료' 버튼 → 확인 창(글자 검사) → 확인. ★쓰기. 사용: python -I swbu0102_close.py 7 look|apply
import sys, re
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP
from wehago_paystmt_sheet_axtax import open_screen
import dohwa_payroll_check_axtax as dc
D = ".WSC_LUXDraggableDialog:visible, .WSC_LUXDialog:visible"
dc.MARK.setdefault("SWBU0102", "사업소득자료입력")
m, step = int(sys.argv[1]), sys.argv[2]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "에이블투앤티포", "에이블투앤티포")
    if not sa: sys.exit(why)
    try:
        dc.nav(sa, "SWBU0102"); sa.wait_for_timeout(2000)
        sa.locator("div.fakebutton", has_text="달력 열기").first.click(); sa.wait_for_timeout(1000)
        sa.locator("td.date_day button:visible").filter(has_text=re.compile(rf"^{m}월$")).click(); sa.wait_for_timeout(2000)
        sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(3000)
        if sa.locator("span.fakeinput:visible").first.inner_text().strip() != f"2026.{m:02d}": sys.exit("지급년월 안 바뀜")
        btn = [b.strip() for b in sa.locator("button:visible").all_inner_texts() if "완료" in b]
        print("완료 버튼:", btn)
        if step == "apply":
            b = sa.get_by_role("button", name="완료", exact=True)
            if b.count() != 1: sys.exit("완료 버튼 하나 아님 — 멈춤")
            b.click(); sa.wait_for_timeout(2000)
            t = sa.locator(D).all_inner_texts(); print("창", t)
            if len(t) == 1 and "완료" in t[0] and "확인" in t[0]:
                sa.locator(D).get_by_role("button", name="확인").first.click(); sa.wait_for_timeout(2500)
                t2 = sa.locator(D).all_inner_texts(); print("뒤 창", t2)
                if t2: sa.locator(D).get_by_role("button", name="확인").first.click(); sa.wait_for_timeout(1000)
            print("뒤 버튼:", [b.strip() for b in sa.locator("button:visible").all_inner_texts() if "완료" in b])
    finally:
        sa.close()
