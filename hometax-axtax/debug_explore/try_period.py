# 조사용(조회만): 달력으로 기간 맞추기 시험
import sys
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from wehago_paystmt_close_axtax import open_company, set_period
from wehago_payroll_check_axtax import CDP
sys.stdout.reconfigure(encoding="utf-8")
biz, want, scr, m1, m2 = sys.argv[1:6]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa, why = open_company(c, main, biz, want, scr)
    print("열기", why)
    seen = []
    sa.on("request", lambda r: seen.append(r.url.split("/smarta/")[-1][:90]) if scr.lower() in r.url else None)
    print("기간", set_period(sa, int(m1), int(m2)))
    print("요청", seen)
    sa.screenshot(path=r"C:\hometax-axtax\debug_explore\마감조사\기간_%s.png" % scr)
    sa.close()
