"""조사(읽기만): 급여 SmartA 메뉴 목록과 사원등록 화면 응답 필드. 이름·값은 찍지 않는다."""
import sys,re,json
sys.path.insert(0,r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_yearend_work_axtax as yw, wehago_payroll_ledger_axtax as pl, wehago_payroll_check_axtax as pc
n=int(sys.argv[1]); sid=sys.argv[2] if len(sys.argv)>2 else None
t=[x for x in pc.load_targets(set()) if x[0]==n][0]
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(pc.CDP).contexts[0]
    main=pl.main_tab(c); main.bring_to_front()
    sa,why=yw.open_pay(c,main,t[2])
    if not sa: sys.exit(why)
    try:
        print("연도",yw.year_btn(sa).inner_text())
        got=[]; sa.on("response",lambda r: got.append(r) if "smarta" in r.url else None)
        for k in range(0,9):
            a=sa.locator(f"a#menu_{k}")
            if not a.count(): continue
            if sid is None:
                a.first.click(); sa.wait_for_timeout(1200)
                print(k,a.first.inner_text().strip(),sa.evaluate("()=>[...document.querySelectorAll('a.text_link')].filter(e=>e.offsetParent).map(e=>e.id+' '+e.innerText.trim())"))
        if sid:
            sa.locator(f"a#{sys.argv[3]}").first.click(); sa.wait_for_timeout(1500)
            sa.locator(f"a#{sid}.text_link:visible").first.click(); sa.wait_for_timeout(7000)
            print("창:",[re.sub(r"\s+"," ",x)[:80] for x in sa.locator(pc.DLG).all_inner_texts()])
            for r in got:
                try: j=r.json()
                except Exception: continue
                rows=j if isinstance(j,list) else next((v for v in j.values() if isinstance(v,list)),[]) if isinstance(j,dict) else []
                if rows and isinstance(rows[0],dict):
                    ks=list(rows[0]); print(r.request.method,r.url.split("smarta.wehago.com")[-1].split("?")[0],len(rows),[k for k in ks if re.search("enter|retire|insur|social|emp|birth|krname|nation|gain|loss|nps|acq",k)][:40])
    finally: sa.close()
