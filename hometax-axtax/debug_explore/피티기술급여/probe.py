# -*- coding: utf-8 -*-
"""피티솔루션·도화기술 11·12월 지급일 목록(읽기) + 11월 구분 2 내려받기(양식). 금액은 안 찍음."""
import sys, os, re, shutil, tempfile
H = os.path.dirname(os.path.abspath(__file__)); R = os.path.dirname(os.path.dirname(H))
sys.path.insert(0, R); sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import open_screen, paydays
from wehago_payroll_check_axtax import CDP
from dohwa_payroll_check_axtax import download_run
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [g for g in c.pages if "wehago.com/#/main" in g.url][0]
    for firm in ("도화기술", "피티솔루션"):
        last = None
        for m in (11, 12):
            sa, why = open_screen(c, main, firm, firm)
            if not sa:
                print(firm, why); break
            try:
                d, days = paydays(sa, 2026, m)
                print(firm, m, [(x.get("fg_pay"), x.get("dt_pay"), x.get("num")) for x in days] if d else days)
            finally:
                sa.close()
            if m == 11 and d:
                last = [re.sub(r"\D", "", str(x["dt_pay"]))[:8] for x in days if str(x.get("fg_pay")) == "2"]
        if last and len(last) == 1:
            sa, why = open_screen(c, main, firm, firm)
            try:
                f, _ = download_run(sa, 2026, 11, last[0], "2", tempfile.mkdtemp())
                dst = os.path.join(H, f"{firm}_급여자료_2026-11_내려받기" + os.path.splitext(f)[1]); shutil.copy(f, dst)
            finally:
                sa.close()
            ws = openpyxl.load_workbook(dst).active
            print(dst[-30:], ws.dimensions)
            print([(ws.cell(1, k).value, ws.cell(2, k).value) for k in range(1, ws.max_column + 1)])
            for r in range(3, ws.max_row + 1):
                print(ws.cell(r, 1).value, ws.cell(r, 2).value, [ws.cell(2, k).value or ws.cell(1, k).value for k in range(3, ws.max_column + 1) if ws.cell(r, k).value])
