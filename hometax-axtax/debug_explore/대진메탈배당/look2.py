# 읽기만: 새 탭에서 신고서 저장본 [확인] → 부표-거주자 탭 열고 그리드·캡처. 저장 안 함
import sys,os,json
sys.path.insert(0,r'C:\hometax-axtax')
from wehago_interest_wht_axtax import *
import wehago_wht_half_axtax as H
D=os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(CDP).contexts[0]
    sa=open_firm(c,'대진메탈')
    try:
        go(sa,'SWTA0101',first=True)
        try: H.set_period(sa,7,12)
        except SystemExit as e: print('기간 재시도',e)
        j,saved=H.query(sa,7,12,'확인'); print('저장본',saved,'마감',j['header'].get('yn_close'),{k:v[0] for k,v in H.wht_rows(j).items()})
        json.dump(j,open(os.path.join(D,'신고서_지금.json'),'w',encoding='utf-8'),ensure_ascii=False)
        print('손조정',H.manual_adjust(j))
        sa.locator('a:visible,button:visible,li:visible').filter(has_text='부표-거주자').last.click(); sa.wait_for_timeout(2500)
        print('창',dlg(sa)); sa.screenshot(path=os.path.join(D,'부표.png'))
        b=[cv.bounding_box() for cv in sa.locator('canvas:visible').all()]; print(b)
        sa.mouse.click(b[0]['x']+b[0]['width']*0.33,b[0]['y']+80); sa.wait_for_timeout(600)
        r=grid_rows(sa); print(len(r),cur(sa),[(i,x.get('cd_srctax')) for i,x in enumerate(r) if x.get('cd_srctax') in('C24','C30')])
        i=[i for i,x in enumerate(r) if x.get('cd_srctax')=='C24'][0]; print({k:v for k,v in r[i].items()})
        ev(sa,"(i)=>"+G+".setCurrent({dataRow:i,column:'num_incompay'})",i); sa.wait_for_timeout(600); print(cur(sa))
        sa.screenshot(path=os.path.join(D,'부표_C24.png'))
    finally: sa.close()
