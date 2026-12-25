import sys,re,json;sys.path.insert(0,r'C:\hometax-axtax');sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import wehago_slip_add_axtax as S, wehago_payroll_ledger_axtax as L
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(S.CDP).contexts[0]; m=L.main_tab(c)
    print("급여 12월 지급일",L.pay_list(c,m,"7278103528",2026,12)); L.close_smarta(c)
    sa,why=S.open_screen(c,m,"7278103528","대진메탈",menu="SWSA0106")
    if not sa: sys.exit(why)
    try:
        rows=S.query_tab(sa,"근로소득")
        for r in rows[-3:]: print({k:v for k,v in r.items() if v not in (None,"",0)})
        det=S.walk_details(sa,rows,len(rows)-1)
        json.dump([rows,det],open(r"C:\hometax-axtax\debug_explore\대진메탈급여\전표_12월_현재.json","w",encoding="utf-8"),ensure_ascii=False)
        for i in (-2,-1):
            print("==",rows[i]["ym_rvrs"],rows[i]["dt_pay"])
            for g,rs in det[i].items():
                for x in rs if isinstance(rs,list) else []: print(g,{k:v for k,v in x.items() if v not in (None,"",0) and re.match("nm_|am_|mn_|cd_acc|fg_name|amt",k)})
        sa.screenshot(path=r"C:\hometax-axtax\debug_explore\대진메탈급여\전표_12월.png")
    finally: sa.close()
