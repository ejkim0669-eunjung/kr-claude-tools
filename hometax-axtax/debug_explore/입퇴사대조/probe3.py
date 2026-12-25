"""조사(읽기만): SWPM0108 안내창 닫은 뒤(조회 버튼) 오는 응답 구조·화면 캡처."""
import sys,re,time,os
sys.path.insert(0,r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_yearend_work_axtax as yw, wehago_payroll_ledger_axtax as pl, wehago_payroll_check_axtax as pc
t=[x for x in pc.load_targets(set()) if x[0]==int(sys.argv[1])][0]; t0=time.time()
def shape(o,d=0):
    if isinstance(o,dict): return {k:shape(v,d+1) if d<2 else type(v).__name__ for k,v in list(o.items())[:70]}
    if isinstance(o,list): return [len(o),shape(o[0],d+1) if o else None]
    return type(o).__name__
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(pc.CDP).contexts[0]
    main=pl.main_tab(c); main.bring_to_front()
    sa,why=yw.open_pay(c,main,t[2])
    if not sa: sys.exit(why)
    try:
        got=[]; sa.on("response",lambda r: got.append(r) if "swpm0108" in r.url else None)
        sa.locator("a#menu_2").first.click()
        a=sa.locator("a#SWPM0108.text_link:visible").first; a.wait_for(timeout=8000); a.click()
        sa.wait_for_timeout(5000)
        for _ in range(3):
            d=sa.locator(pc.DLG)
            if not d.count(): break
            print("창 버튼:",d.last.locator("button").all_inner_texts())
            x=d.last.get_by_role("button",name="확인"); (x.first if x.count() else d.last.locator("span.WSC_LUXSpriteIcon:visible").first).click(); sa.wait_for_timeout(1200)
        print("버튼:",[b for b in sa.locator("button:visible").all_inner_texts() if b.strip() and len(b)<14][:40])
        n=len(got); q=sa.get_by_role("button",name="조회",exact=True)
        if q.count(): q.first.click(); sa.wait_for_timeout(4000)
        for i,r in enumerate(got):
            try: j=r.json()
            except Exception: continue
            print("조회뒤" if i>=n else "처음",r.request.method,r.url.split("/smarta/")[-1].split("?")[0],str(shape(j))[:1500])
            if "condition" in r.url: print("  보낸 키:",re.sub(r"\d{6,}","#",re.sub("[가-힣]+","한글",r.request.post_data or ""))[:600])
        sa.screenshot(path=sys.argv[2])
    finally: sa.close()
print(f"[시간] {time.time()-t0:.0f}초")
