# 조사용(조회만): 이자배당 응답 12~12 vs 01~12
import sys, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
from wehago_paystmt_close_axtax import open_company, set_period, is_closed
from wehago_payroll_check_axtax import CDP
sys.stdout.reconfigure(encoding="utf-8")
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa, why = open_company(c, main, "7458601353", "도화기술", "SWET0105")
    print("열자마자 마감?", is_closed(sa))
    for m1, m2 in ((12, 12), (1, 12), (4, 12)):
        got = []
        sa.on("response", lambda r: got.append(r) if "swet0105/inter/receipt" in r.url else None)
        print(m1, m2, set_period(sa, m1, m2)); sa.wait_for_timeout(3000)
        for r in got:
            j = r.json()
            print("  ", r.url.split("?")[1][:40], {k: (len(v) if isinstance(v, list) else v) for k, v in j.items()},
                  "sum:", {k: v for k, v in (j.get("sum") or [{}])[0].items() if k in ("sum_etemp", "sum_ym_pay")})
        print("  버튼 마감?", is_closed(sa))
    sa.close()
