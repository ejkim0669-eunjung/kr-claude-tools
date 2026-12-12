# -*- coding: utf-8 -*-
"""도화구조 귀속 11월 지급일자 창 → '추가입력' 버튼 클릭(키 Esc 아님) → 뜨는 화면 사진·글자만. 그 다음은 누르지 않음."""
import sys, os
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import open_screen, paydays
from wehago_payroll_check_axtax import CDP
OUT = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "도화구조", "도화구조")
    if not sa:
        sys.exit(why)
    d, days = paydays(sa, 2026, 11)
    if d is None:
        sys.exit(days)
    print("11월 지급일:", [(str(x["dt_pay"]), x.get("num"), x.get("fg_pay")) for x in days])
    d.locator("button", has_text="추가입력").click(); sa.wait_for_timeout(2500)
    sa.screenshot(path=os.path.join(OUT, "추가입력후.png"))
    for sel in (".WSC_LUXDraggableDialog:visible", ".WSC_LUXDialog:visible"):
        x = sa.locator(sel)
        for i in range(x.count()):
            print(sel, i, x.nth(i).inner_text()[:300].replace("\n", " / "))
    print("화면 조건:", sa.locator("span.fakeinput:visible").all_inner_texts()[:3])
    print("포커스:", sa.evaluate("document.activeElement && (document.activeElement.tagName+' '+document.activeElement.className+' '+(document.activeElement.value||''))"))
