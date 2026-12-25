# ★마감: 열린 '마감 리스트' 창의 마감(F3) → 결과 창 기록, 닫고 '작성조회' 목록으로 확인
import sys,os,json
sys.path.insert(0,r'C:\hometax-axtax')
from wehago_interest_wht_axtax import *
D=os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(CDP).contexts[0]
    t=[x for x in c.pages if 'SWTA0112' in x.url and '대진메탈' in x.title()]; assert len(t)==1; sa=t[0]; sa.set_default_timeout(8000)
    d=sa.locator(DLG).filter(has_text='마감 리스트'); assert d.count()==1
    d.locator('button',has_text='마감(F3)').click(); sa.wait_for_timeout(3500); print('뒤 창',dlg(sa)); sa.screenshot(path=os.path.join(D,'l7a.png'))
    x=sa.locator(DLG).filter(has_text='완료')
    if x.count()==1: x.locator('button:visible',has_text='확인').first.click(); sa.wait_for_timeout(1500)
    if dlg(sa): raise SystemExit(f'남은 창 {dlg(sa)} — 사람 확인')
    j=wait_resp(sa,'swta0112/new/singolist',lambda: sa.get_by_role('button',name='작성조회',exact=True).click())
    json.dump(j,open(os.path.join(D,'local_마감뒤목록.json'),'w',encoding='utf-8'),ensure_ascii=False)
    m=lambda v:f'<{len(str(abs(int(v))))}자리>' if isinstance(v,(int,float)) and abs(v)>9999999 or isinstance(v,float) and v>999 else v
    for r in j: print({k:m(v) for k,v in r.items() if v not in (None,'')})
    sa.screenshot(path=os.path.join(D,'l7b.png'))
