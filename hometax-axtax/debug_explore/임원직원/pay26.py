"""읽기만: 급여자료 월별 사람별 지급·고용보험. 인자: 회사 사업자번호 월..."""
import sys,tempfile,json;sys.path.insert(0,r"C:\hometax-axtax");sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from playwright.sync_api import sync_playwright
import wehago_payroll_ledger_axtax as L
from wehago_paystmt_sheet_axtax import open_screen
from dohwa_payroll_check_axtax import download_run
firm,biz=sys.argv[1:3]; out={}
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(L.CDP).contexts[0]; m=L.main_tab(c)
    sa,why=open_screen(c,m,biz,"")
    if not sa: sys.exit(why)
    try:
        for mm in map(int,sys.argv[3:]):
            for fg in (("2","5") if (firm,mm)==("아리씨엠",1) else ("2",)):
                dt="-"
                try: f=download_run(sa,2026,mm,None,fg,tempfile.mkdtemp())[0]
                except BaseException as e: print(mm,fg,"실패",str(e).splitlines()[0][:120]); sa.screenshot(path=rf"C:\hometax-axtax\debug_explore\임원직원\실패_{firm}_{mm}.png"); break
                print(mm,"월 구분",fg,flush=True)
                ws=openpyxl.load_workbook(f).active; h=[ws.cell(2,k).value or ws.cell(1,k).value for k in range(1,ws.max_column+1)]
                for i in range(3,ws.max_row+1):
                    r={str(k):ws.cell(i,j).value for j,k in enumerate(h,1) if k and ws.cell(i,j).value not in(None,"",0,"0")}
                    if ws.cell(i,2).value: out.setdefault(f"{mm}|{dt}|{fg}",[]).append(r); print("  ",dt,fg,{k:v for k,v in r.items() if k in("사원명","성명","지급액계","지급총액","고용보험","상여","기본급","차인지급액")})
    finally: sa.close()
json.dump(out,open(rf"C:\hometax-axtax\debug_explore\임원직원\급여_{firm}_{'_'.join(sys.argv[3:])}.json","w",encoding="utf-8"),ensure_ascii=False)
