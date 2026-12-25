# 읽기만: SWTA0112 '작성조회' 목록 보기
import sys,os,json
sys.path.insert(0,r'C:\hometax-axtax')
from wehago_interest_wht_axtax import *
D=os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(CDP).contexts[0]; sa=open_firm(c,'대진메탈')
    try:
        L=[]
        def h(r):
            if '/smarta/' in r.url and 'environ' not in r.url:
                try: L.append((r.request.method,r.url,r.json()))
                except Exception: pass
        go(sa,'SWTA0112',first=True); sa.on('response',h)
        sa.get_by_role('button',name='작성조회',exact=True).click(); sa.wait_for_timeout(3000)
        json.dump(L,open(os.path.join(D,'local_작성조회.json'),'w',encoding='utf-8'),ensure_ascii=False)
        for m,u,j in L: print(m,u.split('?')[0][-60:],u.split('?')[-1][:120],type(j).__name__,len(j))
        print(dlg(sa)); sa.screenshot(path=os.path.join(D,'local2.png'))
    finally: sa.close()
