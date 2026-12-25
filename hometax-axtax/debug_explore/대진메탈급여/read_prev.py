# -*- coding: utf-8 -*-
"""조사용(2026-12-23): 대진메탈 급여자료입력 10~12월 지급일 목록 + 11월 내려받기(업로드 양식). 읽기만."""
import sys, os, re
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import open_screen, paydays
from wehago_payroll_check_axtax import CDP
from dohwa_payroll_check_axtax import download_run
OUT = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [g for g in c.pages if "wehago.com/#/main" in g.url][0]
    last = None
    for m in (10, 11, 12):
        sa, why = open_screen(c, main, "7278103528", "대진메탈")
        if not sa: sys.exit(why)
        try:
            d, days = paydays(sa, 2026, m)
            print(m, days if d is None else [{k: x.get(k) for k in ("dt_pay", "fg_pay", "num", "yn_close")} for x in days])
            if m == 11 and d is not None: last = days
        finally: sa.close()
    if last:
        x = max(last, key=lambda k: int(k.get("num") or 0))
        sa, why = open_screen(c, main, "7278103528", "대진메탈")
        try:
            print(download_run(sa, 2026, 11, re.sub(r"\D", "", str(x["dt_pay"]))[:8], str(x["fg_pay"]), OUT))
        finally: sa.close()
