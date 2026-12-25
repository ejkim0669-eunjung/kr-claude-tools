import sys;sys.path.insert(0,r"C:\hometax-axtax");sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_payroll_ledger_axtax as L
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(L.CDP).contexts[0]; m=L.main_tab(c)
    print("완료 결과",L.done_one(c,m,"7278103528",2026,12) or "완료"); L.close_smarta(c)
    print([(x["dt_pay"],x["num"],"yn_close",x["yn_close"]) for x in L.pay_list(c,m,"7278103528",2026,12)]); L.close_smarta(c)
