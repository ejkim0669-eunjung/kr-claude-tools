"""지급일 변경 뒤: 지급일 목록 + 12/24 급여 내려받아 기준(12/25 업로드본 대조값) 파일과 칸 대조. 읽기만."""
import sys,shutil,tempfile;sys.path.insert(0,r"C:\hometax-axtax");sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from playwright.sync_api import sync_playwright
import wehago_payroll_ledger_axtax as L
from wehago_paystmt_sheet_axtax import open_screen
from dohwa_payroll_check_axtax import download_run
D=r"C:\hometax-axtax\debug_explore\대진메탈급여"; day=sys.argv[1]; out=D+rf"\급여자료_{day}.xlsx"
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(L.CDP).contexts[0]; m=L.main_tab(c)
    if day=="20261224": print("지급일",[(x["dt_pay"],x["fg_pay"],x["num"],x["yn_close"],x["am_allowpay"],x["am_orpay"]) for x in L.pay_list(c,m,"7278103528",2026,12)]); L.close_smarta(c)
    sa,why=open_screen(c,m,"7278103528","대진메탈")
    if not sa: sys.exit(why)
    try: shutil.copyfile(download_run(sa,2026,12,day,"2",tempfile.mkdtemp())[0],out)
    finally: sa.close()
v=lambda f:[[str(x or "") for x in r] for r in openpyxl.load_workbook(f).active.iter_rows(values_only=True)]
print("줄",len(v(out)))
if day=="20261224":
    a,b=v(D+r"\급여자료_20261225.xlsx"),v(out); print("바꾸기 전과 모든 칸 같음",a==b, "" if a==b else [(i,x,y) for i,(p,q) in enumerate(zip(a,b)) for x,y in zip(p,q) if x!=y][:10])
