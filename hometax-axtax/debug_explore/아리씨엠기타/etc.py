"""읽기만: 아리씨엠 기타이자배당 집계 줄 원본(이름·주민번호 뺌)."""
import sys,json;sys.path.insert(0,r"C:\hometax-axtax");sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_paystmt_sheet_axtax as M, wehago_payroll_ledger_axtax as L
raw={}; org=M.by_month
def bm(rows,dk,*a):
    raw[dk]=[{k:v for k,v in r.items() if not any(s in k.lower() for s in("social","addr","tel","email","acct","nm_","name","bank"))} for r in rows]; return org(rows,dk,*a)
M.by_month=bm
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(M.CDP).contexts[0]; m=L.main_tab(c)
    sa,res=M.read_others(c,m,"1798603398","아리씨엠",2026,r"C:\hometax-axtax\debug_explore\아리씨엠기타","41")
    if sa: sa.screenshot(path=r"C:\hometax-axtax\debug_explore\아리씨엠기타\퇴직.png"); sa.close()
    print(json.dumps(res,ensure_ascii=False,indent=0)); print("기타 줄")
    for r in raw.get("ymd_pay",[]): print({k:v for k,v in r.items() if v not in(None,"",0,"0")})
