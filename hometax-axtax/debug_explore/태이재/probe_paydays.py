# 태이재 급여자료입력 지급일 목록 읽기만 (2026-12-10). 사용: python -I probe_paydays.py 검색어 월...
import sys, os, re
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..")))
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_paystmt_sheet_axtax import open_screen, paydays
from wehago_payroll_check_axtax import CDP
q, months = sys.argv[1], [int(x) for x in sys.argv[2:]]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [pg for pg in c.pages if "wehago.com/#/main" in pg.url][0]
    for m in months:
        sa, why = open_screen(c, main, q, "태이재")
        if not sa: sys.exit(why)
        try:
            d, days = paydays(sa, 2026, m)
            print(m, "월:", why if d is None else [(x.get("dt_pay"), x.get("fg_pay"), x.get("num")) for x in days])
        finally:
            sa.close()
