"""읽기만: 아리씨엠 1~7월 급여 지급일 목록 + 7월 급여자료(사람은 번호로)."""
import sys,tempfile;sys.path.insert(0,r"C:\hometax-axtax");sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from playwright.sync_api import sync_playwright
import wehago_payroll_ledger_axtax as L
from wehago_paystmt_sheet_axtax import open_screen
from dohwa_payroll_check_axtax import download_run
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(L.CDP).contexts[0]; m=L.main_tab(c)
    for mm in (6,7):
        rows=L.pay_list(c,m,"1798603398",2026,mm); L.close_smarta(c); print(mm,"월",[(x["dt_pay"],x["fg_pay"],x["num"],x["yn_close"],x["am_allowpay"],x["am_deductpay"]) for x in rows])
        if mm!=7: continue
        for x in rows:
            sa,why=open_screen(c,m,"1798603398","아리씨엠")
            try: f=download_run(sa,2026,7,x["dt_pay"],x["fg_pay"],tempfile.mkdtemp())[0]
            finally: sa.close()
            ws=openpyxl.load_workbook(f).active; H=[[ws.cell(r,k).value for k in range(1,ws.max_column+1)] for r in (1,2)]; h=[b or a for a,b in zip(*H)]
            for i in range(3,ws.max_row+1): print(x["dt_pay"],x["fg_pay"],i,{k:v for k,v in zip(h,[ws.cell(i,j).value for j in range(1,len(h)+1)]) if v not in(None,"",0,"0") and k and "사원명" not in str(k) and "성명" not in str(k)})
