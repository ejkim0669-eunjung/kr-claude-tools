# -*- coding: utf-8 -*-
"""도화기술 12월 지급일 목록(읽기) + 추가 인쇄 창 상태"""
import sys; sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import open_screen, paydays
import wehago_payroll_ledger_axtax as L
print("인쇄 창", len(L._wins(L.PRINT_TITLE)))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(L.CDP).contexts[0]
    print([g.url[:75] for g in c.pages])
    sa, why = open_screen(c, L.main_tab(c), "도화기술", "도화기술")
    if not sa: sys.exit(why)
    try:
        d, days = paydays(sa, 2026, 12)
        print([{k: v for k, v in x.items() if k in ("fg_pay", "dt_pay", "num", "yn_close")} for x in days] if d else days)
        sa.screenshot(path=r"C:\hometax-axtax\debug_explore\피티기술급여\state.png")
    finally: sa.close()
