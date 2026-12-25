# 읽기만: 5번 머리말 / 70번 재무상태표 조회 뒤 화면(창 글자·버튼) 확인
import sys,os,time
sys.path.insert(0,r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import axtax_common as cm, wehago_book_check_axtax as B, wehago_profit_up_axtax as P
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    ctx=p.chromium.connect_over_cdp(cm.CDP).contexts[0]; main=cm.wehago_main(ctx); print("남은 탭",[x.title() for x in ctx.pages if "smarta" in x.url])
    for no,name,biz in B.load_targets({5,70}):
        t=time.time()
        with B.open_sa(ctx,main,biz,name) as sa:
            P.close_dlg(sa)
            if no==5:
                print("명단 상호:",name,"/ 연 탭:",sa.title()); continue
            sa.locator("a#menu_5").first.click(); sa.wait_for_timeout(1500)
            sa.locator("a#SACL0104.text_link").first.click(timeout=8000); sa.wait_for_timeout(4000); sa.evaluate("()=>{location.hash=location.hash.replace(/SACL\\d{4}/,'SACL0105')}"); sa.wait_for_timeout(5000); P.close_dlg(sa)
            log=[]; sa.on("response",lambda r: log.append((r.status,r.request.method,r.url.split("?")[0][-60:])) if "sacl0105" in r.url else None)
            sa.get_by_role("button",name="조회",exact=True).locator("visible=true").last.click(); sa.wait_for_timeout(5000)
            print(log)
            for d in sa.locator("[class*=ialog]:visible,[class*=popup]:visible").all()[:6]: print("창:",d.inner_text()[:300].replace("\n"," | "))
