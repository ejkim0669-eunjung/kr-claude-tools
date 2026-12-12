# -*- coding: utf-8 -*-
"""조사: 도화구조 귀속 2026.11 지급일 목록만 보고 창 사진. 지급일 창은 X 로 닫고 탭은 남겨 둠(다음 단계에서 씀)."""
import sys, os
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import open_screen, paydays
from wehago_payroll_check_axtax import CDP
OUT = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    for pg in c.pages:
        if "SWSA0101" in pg.url:
            pg.close()
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    sa, why = open_screen(c, main, "도화구조", "도화구조")
    if not sa:
        sys.exit(why)
    d, days = paydays(sa, 2026, 11)
    if d is None:
        sys.exit(days)
    print("11월 지급일 목록:", [(str(x["dt_pay"]), x.get("num"), x.get("fg_pay"), x.get("nm_pay") ) for x in days])
    print("목록 원본 키:", list(days[0].keys()) if days else "없음")
    sa.screenshot(path=os.path.join(OUT, "11월_지급일창.png"))
    print("창 글자:", d.inner_text()[:400])
