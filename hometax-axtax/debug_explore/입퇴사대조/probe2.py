"""조사(읽기만): 사원등록(인사) SWPM0108 이 열릴 때 오는 응답 필드. 이름·값은 찍지 않는다."""
import sys,re,time
sys.path.insert(0,r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_yearend_work_axtax as yw, wehago_payroll_ledger_axtax as pl, wehago_payroll_check_axtax as pc
t=[x for x in pc.load_targets(set()) if x[0]==int(sys.argv[1])][0]; t0=time.time()
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(pc.CDP).contexts[0]
    main=pl.main_tab(c); main.bring_to_front()
    sa,why=yw.open_pay(c,main,t[2])
    if not sa: sys.exit(why)
    try:
        got=[]; sa.on("response",lambda r: got.append(r) if "smarta" in r.url else None)
        sa.locator("a#menu_2").first.click()
        a=sa.locator("a#SWPM0108.text_link:visible").first; a.wait_for(timeout=8000)
        with sa.expect_response(lambda r:"swpm0108" in r.url.lower() and "json" in (r.headers.get("content-type") or ""),timeout=15000): a.click()
        sa.wait_for_timeout(3000)
        print("창:",[re.sub(r"\s+"," ",x)[:80] for x in sa.locator(pc.DLG).all_inner_texts()])
        for r in got:
            try: j=r.json()
            except Exception: continue
            rows=j if isinstance(j,list) else next((v for v in j.values() if isinstance(v,list)),[]) if isinstance(j,dict) else []
            u=r.url.split("smarta.wehago.com")[-1]
            if rows and isinstance(rows[0],dict):
                ks=list(rows[0]); f=[k for k in ks if re.search("enter|retire|insur|social|_emp|birth|krname|gain|loss|nps|acq|da_|yn_",k)]
                print(r.request.method,u.split("?")[0],[q.split("=")[0]+"="+re.sub(r"\d{5,}","#",q.split("=")[-1])[:8] for q in u.split("?")[-1].split("&")][:8],len(rows),f[:60])
                if "da_enter" in ks or "dt_enter" in ks:
                    e="da_enter" if "da_enter" in ks else "dt_enter"; q="da_retire" if "da_retire" in ks else "dt_retire"
                    print("   입사일 있음",sum(bool(x[e]) for x in rows),"퇴사일 있음",sum(bool(x.get(q)) for x in rows))
    finally: sa.close()
print(f"[시간] {time.time()-t0:.0f}초")
