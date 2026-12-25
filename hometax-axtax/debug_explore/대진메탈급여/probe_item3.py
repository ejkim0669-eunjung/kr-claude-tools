# -*- coding: utf-8 -*-
"""조사용(2026-12-23): 12월 달을 고른 뒤 '수당/공제등록' 창 보기(저장 안 함)."""
import sys, os, json, re
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import open_screen
from wehago_payroll_check_axtax import CDP
OUT = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [g for g in c.pages if "wehago.com/#/main" in g.url][0]
    sa, why = open_screen(c, main, "7278103528", "대진메탈")
    if not sa: sys.exit(why)
    try:
        def on(r):
            if "swsa" in r.url and r.request.method == "GET":
                try: t = json.dumps(r.json(), ensure_ascii=False)
                except Exception: return
                print("응답", re.sub(r"\?.*", "", r.url)[-60:], t[:3500])
        pass
        sa.get_by_role("button", name="수당/공제등록").click(); sa.wait_for_timeout(3000); sa.on("response", on); sa.get_by_text("공제등록", exact=True).last.click(); sa.wait_for_timeout(3000)
        for d in sa.locator(".WSC_LUXDraggableDialog:visible, .WSC_LUXDialog:visible, ._isDialog:visible").all():
            print("창:", d.inner_text()[:1500].replace("\n", " / "))
        print("주소:", sa.url[-60:])
        sa.screenshot(path=os.path.join(OUT, "공제등록.png"))
    finally: sa.close()
