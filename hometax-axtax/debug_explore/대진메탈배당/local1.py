# 읽기만: 지방소득세특별징수납부서 SWTA0112 열고 화면·응답 기록(버튼 안 누름)
import sys,os,json
sys.path.insert(0,r'C:\hometax-axtax')
from wehago_interest_wht_axtax import *
D=os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(CDP).contexts[0]; sa=open_firm(c,'대진메탈')
    try:
        L=[]
        def h(r):
            if 'swta0112' in r.url.lower():
                try: L.append((r.request.method,r.url,r.json()))
                except Exception: pass
        sa.on('response',h)
        go(sa,'SWTA0112',first=True); sa.wait_for_timeout(1500)
        json.dump(L,open(os.path.join(D,'local_열자마자.json'),'w',encoding='utf-8'),ensure_ascii=False)
        for m,u,j in L: print(m,u.split('?')[0][-60:],u.split('?')[-1][:150],type(j).__name__,str(list(j))[:200] if isinstance(j,dict) else len(j))
        print([t for t in sa.locator('button:visible,a:visible').all_inner_texts() if t.strip() and len(t)<20],dlg(sa))
        sa.screenshot(path=os.path.join(D,'local.png'))
    finally: sa.close()
