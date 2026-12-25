import sys,json;sys.path.insert(0,r'C:\hometax-axtax');sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
from wehago_paystmt_sheet_axtax import open_screen
import wehago_slip_trade_axtax as T, inspect
W.FIRM="대진메탈"
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(W.CDP).contexts[0]
    r=W.open_slip(c); sa=r[0] if isinstance(r,tuple) else r
    try:
        G=W.show_period(sa,"1101","1231")
        json.dump(G,open(r"C:\hometax-axtax\debug_explore\대진메탈급여\일반전표_11-12_삭제전.json","w",encoding="utf-8"),ensure_ascii=False)
        print(len(G)); print(sorted(G[0]) if G else "")
        for x in G:
            if "급여" in str(x.get("nm_remark") or x.get("nm_rmk") or x) and (str(x).find("1224")>=0 or str(x).find("1225")>=0 or str(x).find("1125")>=0): print({k:v for k,v in x.items() if v not in (None,"",0,"0")})
    finally: sa.close()
