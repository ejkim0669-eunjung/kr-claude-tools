# 열어 둔 SWTA0112 탭: 납부서 ↔ 신고서·배당입력·급여엑셀 대조, 명세서 탭 → '명세서 불러오기' 눌러 뜨는 창/결과 기록. 마감 안 누름
import sys,os,json,glob
sys.path.insert(0,r'C:\hometax-axtax')
from wehago_interest_wht_axtax import *
import wehago_wht_half_axtax as H
D=os.path.dirname(os.path.abspath(__file__)); J=lambda f:json.load(open(os.path.join(D,f),encoding='utf-8'))
m={r['fg_income']:r for r in J('local_조회.json')[0][2]['main']}
w=J('신고서_저장뒤.json'); A={r['cd_srctax']:r for r in w['grp1']}
pay=[r for s in J('이자배당_11.json')[1] for r in s['grp1']]
print('배당 과표=A60 소득세',m['2']['am_taxstand']==A['A60']['am_incomrtntax'],'배당 지방세=입력합',m['2']['am_regitax']==sum(r['am_inhabit'] for r in pay))
print('근로 과표=A10 소득세',m['4']['am_taxstand']==A['A10']['am_incomrtntax'])
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(CDP).contexts[0]
    t=[x for x in c.pages if 'SWTA0112' in x.url and '대진메탈' in x.title()]; assert len(t)==1,len(t); sa=t[0]
    L=[]
    def h(r):
        if 'swta0112' in r.url.lower():
            try: L.append((r.request.method,r.url,r.json()))
            except Exception: L.append((r.request.method,r.url,None))
    sa.on('response',h)
    sa.get_by_text('명세서',exact=True).last.click(); sa.wait_for_timeout(2000); print('명세서 탭 창',dlg(sa)); sa.screenshot(path=os.path.join(D,'l5a.png'))
    sa.get_by_role('button',name='명세서 불러오기',exact=True).click(); sa.wait_for_timeout(2500); print('불러오기 창',dlg(sa)); sa.screenshot(path=os.path.join(D,'l5b.png'))
    json.dump(L,open(os.path.join(D,'local_명세서.json'),'w',encoding='utf-8'),ensure_ascii=False)
    for a,u,j in L: print(a,u.split('?')[0][-50:],type(j).__name__,str(list(j))[:150] if isinstance(j,dict) else j and len(j))
