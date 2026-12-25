# 읽기만: 사용자가 띄워 둔 신고서 탭 캡처·탭 이름, 새 탭에서 7~12월 이자배당입력(SWET0103) 읽기
import sys,os,json
sys.path.insert(0,r'C:\hometax-axtax')
from wehago_interest_wht_axtax import *
D=os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(CDP).contexts[0]
    for pg in c.pages:
        if 'SWTA0101' in pg.url and '대진메탈' in pg.title():
            pg.screenshot(path=os.path.join(D,'user_wht.png')); print('창',dlg(pg))
            print([t for t in pg.locator('a:visible,button:visible,li:visible').all_inner_texts() if t.strip() and len(t)<25])
    sa=open_firm(c,'대진메탈')
    try:
        go(sa,'SWET0101',first=True)
        reg=grid_rows(sa); json.dump(reg,open(os.path.join(D,'소득자.json'),'w',encoding='utf-8'),ensure_ascii=False)
        print('소득자',[(r.get('cd_income'),r.get('nm_income'),r.get('yn_corp'),r.get('yn_resident'),r.get('yn_for')) for r in reg if r.get('nm_krname')])
        go(sa,'SWET0103')
        for m in range(7,13):
            set_month(sa,m)
            j=wait_resp(sa,f'/swet0103/?ym_pay=2026{m:02d}',lambda: sa.locator('button:visible',has_text='조회').first.click())
            subs=[]
            for i,r in enumerate(j['grp1']):
                if not r.get('nm_krname'): continue
                s=wait_resp(sa,'/swet0103/detail/sub/',lambda i=i: ev(sa,f"(i)=>{G}.setCurrent({{dataRow:i, column:'nm_krname'}})",i))
                subs.append(s)
            json.dump([j,subs],open(os.path.join(D,f'이자배당_{m:02d}.json'),'w',encoding='utf-8'),ensure_ascii=False)
            print(m,'월',len(j['grp1']),'명',[len(s['grp1']) for s in subs], '창',dlg(sa))
            if subs: sa.screenshot(path=os.path.join(D,f'이자배당_{m:02d}.png'))
    finally: sa.close()
