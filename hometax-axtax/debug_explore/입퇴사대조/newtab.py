"""조사(읽기만): 새 메인 탭을 여는 방법 비교."""
import sys,time; sys.path.insert(0,r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_payroll_ledger_axtax as pl
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    print("탭",[x.url[:45] for x in c.pages])
    m=pl.main_tab(c); print("기존 메인 응답",m.evaluate("document.readyState"))
    t=time.time(); pg=c.new_page(); print("새 탭",round(time.time()-t,1))
    try:
        for how in ("goto","js"):
            t=time.time()
            try:
                if how=="goto": pg.goto("https://www.wehago.com/#/main",wait_until="commit",timeout=8000)
                else: pg.evaluate("location.href='https://www.wehago.com/#/main'"); pg.wait_for_timeout(6000)
                print(how,"ok",pg.url[:40],round(time.time()-t,1))
            except Exception as e: print(how,"실패",str(e).splitlines()[0][:100],pg.url[:40])
    finally: pg.close()
    t=time.time()
    try:
        with c.expect_page(timeout=8000) as np: m.evaluate("()=>{window.open('https://www.wehago.com/#/main')}")
        q=np.value; q.wait_for_timeout(5000); print("window.open",q.url[:40],q.get_by_placeholder("회사명, 사업자등록번호").count(),round(time.time()-t,1)); q.close()
    except Exception as e: print("window.open 실패",str(e).splitlines()[0][:100])
