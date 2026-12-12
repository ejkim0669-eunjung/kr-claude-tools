# 태이재 급여자료입력 귀속월 지급일자 창을 열어 버튼·사진만 (읽기만, 아무것도 안 누름). 사용: python -I look_paydays.py 2026-11
import sys, os
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import open_screen, paydays
from wehago_payroll_check_axtax import CDP
y, m = map(int, sys.argv[1].split("-"))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    for pg in c.pages:
        if "smarta.wehago.com" in pg.url and "SWSA0101" in pg.url: pg.close()   # 앞서 열어 둔 탭
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "태이재", "태이재")
    if not sa: sys.exit(why)
    try:
        d, days = paydays(sa, y, m)
        if d is None: sys.exit(days)
        print("줄:", [(x.get("dt_pay"), x.get("fg_pay"), x.get("num")) for x in days], "키:", list(days[0].keys()))
        print("창 버튼:", [b.strip() for b in d.locator("button:visible").all_inner_texts()])
        sa.screenshot(path=os.path.join(os.path.dirname(os.path.abspath(__file__)), "지급일창.png"))
        print("화면 버튼:", [b.get_attribute("id") or b.inner_text().strip()[:10] for b in sa.locator("button:visible").all()][:40])
    finally:
        sa.close()
