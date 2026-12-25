# 읽기만: 시산표 조회 뒤 다음 화면이 막히는 회사 — 화면 확인 (python -I probe_pl.py 26)
import sys,re
sys.path.insert(0,r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import axtax_common as cm, wehago_book_check_axtax as B, wehago_profit_up_axtax as P, wehago_except3_axtax as E
from playwright.sync_api import sync_playwright
if P.others(): raise SystemExit("다른 위하고 작업 도는 중")
with sync_playwright() as p:
    ctx=p.chromium.connect_over_cdp(cm.CDP,timeout=60000).contexts[0]; main=cm.wehago_main(ctx)
    no,name,biz=B.load_targets({int(sys.argv[1])})[0]
    cmo=B.open_sa(ctx,main,biz,name)
    with E.lock(): sa=cmo.__enter__()
    try:
        P.close_dlg(sa); assert P.right(sa,name),"다른 회사"
        sa.locator("a#menu_5").first.click(timeout=15000); sa.wait_for_timeout(1000)
        sa.locator("a#SACL0104.text_link").first.click(timeout=15000); sa.wait_for_timeout(4000); P.close_dlg(sa)
        P.query(sa,"SACL0104"); sa.wait_for_timeout(2500)
        for nm in ("시산표뒤","옮긴뒤"):
            print(nm,[b.inner_text().replace("\n"," ")[:20] for b in sa.locator("button:visible").all()][-12:])
            sa.screenshot(path=rf"C:\hometax-axtax\debug_explore\이익비교\probe_{nm}.png")
            sa.evaluate("()=>{location.hash=location.hash.replace(/SACL\\d{4}/,'SACL0105')}"); sa.wait_for_timeout(4000)
    finally: cmo.__exit__(None,None,None)
