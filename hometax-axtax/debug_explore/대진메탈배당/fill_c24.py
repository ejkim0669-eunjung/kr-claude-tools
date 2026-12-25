"""★쓰기: 신고서(SWTA0101) 저장본의 부표-거주자 C24(일반과세 배당)를 A60 과 같게 채우고 저장 → 재조회 대조. 마감 안 함.
인자 없음 = 넣어 보고 저장하지 않음, --save = 저장. --check = 저장본 읽기만."""
import sys,os,json
sys.path.insert(0,r'C:\hometax-axtax')
from wehago_interest_wht_axtax import *
import wehago_wht_half_axtax as H
D=os.path.dirname(os.path.abspath(__file__)); F=('num_incompay','am_totincom','am_incomrtntax')
def load(sa):
    sa.wait_for_timeout(1500)
    for _ in range(6):
        try: H.set_period(sa,7,12); break
        except SystemExit as e: print('기간 다시',str(e)[:70]); sa.keyboard.press('Tab'); sa.wait_for_timeout(1200)
    j,saved=H.query(sa,7,12,'확인')
    if not saved or j['header'].get('yn_close')=='2': raise SystemExit('저장본 없음/마감본 — 멈춤')
    return j
val=lambda j,g,code:tuple(int(next(x for x in j[g] if x['cd_srctax']==code)[k] or 0) for k in F)
def verify(sa,before,a60):
    H.nav(sa,'SWTA0101'); j=load(sa)
    json.dump(j,open(os.path.join(D,'신고서_저장뒤.json'),'w',encoding='utf-8'),ensure_ascii=False)
    print('저장본 C24=A60',val(j,'grp2','C24')==a60,'/ C30=A60',val(j,'grp2','C30')==a60,'/ 본표 그대로',H.wht_rows(j)==before)
    print('부표 채워진 줄',[x['cd_srctax'] for x in j['grp2'] if x.get('num_incompay') or x.get('am_totincom')])
    return val(j,'grp2','C24')==a60==val(j,'grp2','C30') and H.wht_rows(j)==before
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(CDP).contexts[0]; sa=open_firm(c,'대진메탈')
    try:
        go(sa,'SWTA0101',first=True); j=load(sa); before=H.wht_rows(j); a60=val(j,'grp1','A60')
        old=json.load(open(r'C:\hometax-axtax\debug_explore\신고서반기\대진메탈_07-12_저장본.json',encoding='utf-8'))
        print('본표 = 앞서 대조한 저장본',H.wht_rows(old)==before)
        sub=json.load(open(os.path.join(D,'이자배당_11.json'),encoding='utf-8'))[1]
        pay=[r for s in sub for r in s['grp1']]
        if a60!=(len(sub),sum(int(r['am_pay']) for r in pay),sum(int(r['am_income']) for r in pay)): raise SystemExit('A60 ≠ 배당 입력자료 — 멈춤')
        if H.manual_adjust(j): raise SystemExit('부표 등에 이미 값 있음 — 멈춤')
        sa.locator('a:visible,button:visible,li:visible').filter(has_text='부표-거주자').last.click(); sa.wait_for_timeout(2500)
        b=sa.locator('canvas:visible').first.bounding_box(); sa.mouse.click(b['x']+b['width']*.33,b['y']+80); sa.wait_for_timeout(500)
        i=[k for k,x in enumerate(grid_rows(sa)) if x.get('cd_srctax')=='C24'][0]
        for col,v in zip(F,a60):
            ev(sa,"([i,c])=>"+G+".setCurrent({dataRow:i,column:c})",[i,col]); sa.wait_for_timeout(400)
            text_cell(sa,col,str(v))
        r={x['cd_srctax']:tuple(int(x[k] or 0) for k in F) for x in grid_rows(sa)}
        print('화면 C24',r['C24']==a60,'C30',r['C30']==a60,'창',dlg(sa)); sa.screenshot(path=os.path.join(D,'채운뒤.png'))
        if '--save' not in sys.argv: print('저장 안 함'); sys.exit()
        if r['C24']!=a60 or r['C30']!=a60 or dlg(sa): raise SystemExit('값 다름 — 저장 안 함')
        sa.locator('button:visible',has_text=re.compile(r'^\s*저장\s*$')).first.click(); sa.wait_for_timeout(1500)
        d=sa.locator(DLG).filter(has_text='저장 하시겠습니까')
        if d.count()!=1: raise SystemExit(f'저장 창 이상 {dlg(sa)}')
        d.get_by_role('button',name='확인',exact=True).click(); sa.wait_for_timeout(3000); print('저장 뒤 창',dlg(sa))
        print('재검사','통과' if verify(sa,before,a60) else '이상')
    finally: sa.close()
