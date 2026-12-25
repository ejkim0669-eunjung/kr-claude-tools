# 읽기만: 마감 여부·부표 확인 → 같은 탭에서 지방소득세특별징수납부서(SWTA0112) 열어 기록
import sys,os,json
sys.path.insert(0,r'C:\hometax-axtax')
from wehago_interest_wht_axtax import *
import wehago_wht_half_axtax as H
D=os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(CDP).contexts[0]; sa=open_firm(c,'대진메탈')
    try:
        go(sa,'SWTA0101',first=True); sa.wait_for_timeout(1500)
        for _ in range(6):
            try: H.set_period(sa,7,12); break
            except SystemExit: sa.keyboard.press('Tab'); sa.wait_for_timeout(1200)
        j,_=H.query(sa,7,12,'확인')
        b=json.load(open(os.path.join(D,'신고서_저장뒤.json'),encoding='utf-8'))
        print('마감값',j['header'].get('yn_close'),'본표 같음',H.wht_rows(j)==H.wht_rows(b),'부표 같음',[(x['cd_srctax'],x['num_incompay'],x['am_totincom'],x['am_incomrtntax']) for x in j['grp2']]==[(x['cd_srctax'],x['num_incompay'],x['am_totincom'],x['am_incomrtntax']) for x in b['grp2']],flush=True)
        L=[]
        def h(r):
            if 'swta0112' in r.url.lower():
                try: L.append((r.request.method,r.url,r.json()))
                except Exception: pass
        sa.on('response',h); go(sa,'SWTA0112'); sa.wait_for_timeout(1500)
        json.dump(L,open(os.path.join(D,'local_열자마자.json'),'w',encoding='utf-8'),ensure_ascii=False)
        for m,u,x in L: print(m,u.split('?')[0][-60:],u.split('?')[-1][:120],str(list(x))[:200] if isinstance(x,dict) else len(x))
        print([t for t in sa.locator('button:visible,a:visible').all_inner_texts() if t.strip() and len(t)<20],dlg(sa))
        sa.screenshot(path=os.path.join(D,'local.png'))
    finally: sa.close()
