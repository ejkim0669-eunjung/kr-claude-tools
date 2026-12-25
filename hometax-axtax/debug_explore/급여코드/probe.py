# 읽기만: 6곳 일반전표 1/1~12/31 → json
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
from axtax_common import CDP
OUT = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as pw:
    c = pw.chromium.connect_over_cdp(CDP).contexts[0]
    for f in sys.argv[1:]:
        W.FIRM = f
        try:
            sa = W.open_slip(c); G = W.show_period(sa, "0101", "1231")
            if not G: sa.wait_for_timeout(2000); G = W.show_period(sa, "0101", "1231")
            json.dump(G, open(os.path.join(OUT, f"{f}_slip.json"), "w", encoding="utf-8"), ensure_ascii=False)
            print(f, len(G), "줄"); sa.close()
        except Exception as e:
            print(f, "멈춤", e)
