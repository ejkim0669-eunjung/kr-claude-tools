# 읽기만: 저장본 [확인]으로 열고 부표-거주자 C24 로 이동, 탭은 열어 둠
import sys,os
sys.path.insert(0,r'C:\hometax-axtax')
from wehago_interest_wht_axtax import *
import wehago_wht_half_axtax as H
D=os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(CDP).contexts[0]; sa=open_firm(c,'대진메탈')
    go(sa,'SWTA0101',first=True); sa.wait_for_timeout(1500)
    for _ in range(6):
        try: H.set_period(sa,7,12); break
        except SystemExit: sa.keyboard.press('Tab'); sa.wait_for_timeout(1200)
    j,saved=H.query(sa,7,12,'확인')
    print('저장본',saved,'마감',j['header'].get('yn_close'),{k:v[0] for k,v in H.wht_rows(j).items()},[x['cd_srctax'] for x in j['grp2'] if x.get('num_incompay')])
    sa.locator('a:visible,button:visible,li:visible').filter(has_text='부표-거주자').last.click(); sa.wait_for_timeout(2000)
    b=sa.locator('canvas:visible').first.bounding_box(); sa.mouse.click(b['x']+b['width']*.33,b['y']+80); sa.wait_for_timeout(500)
    i=[k for k,x in enumerate(grid_rows(sa)) if x.get('cd_srctax')=='C24'][0]
    ev(sa,"(i)=>"+G+".setCurrent({dataRow:i,column:'num_incompay'})",i); sa.wait_for_timeout(500)
    sa.bring_to_front(); sa.screenshot(path=os.path.join(D,'열어둠.png')); print('창',dlg(sa))
