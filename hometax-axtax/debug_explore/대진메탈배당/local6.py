# 열어 둔 SWTA0112 탭: 명세서 이자배당 대조 → 맞으면 '마감' 눌러 창 글자 기록(확인은 아직 안 누름)
import sys,os,json
sys.path.insert(0,r'C:\hometax-axtax')
from wehago_interest_wht_axtax import *
D=os.path.dirname(os.path.abspath(__file__)); J=lambda f:json.load(open(os.path.join(D,f),encoding='utf-8'))
pay=[r for s in J('이자배당_11.json')[1] for r in s['grp1']]
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(CDP).contexts[0]
    t=[x for x in c.pages if 'SWTA0112' in x.url and '대진메탈' in x.title()]; assert len(t)==1; sa=t[0]
    sa.get_by_role('button',name='이자배당',exact=True).click(); sa.wait_for_timeout(2500); sa.screenshot(path=os.path.join(D,'l6a.png'))
    cv=[x.bounding_box() for x in sa.locator('canvas:visible').all()]; sa.mouse.click(cv[0]['x']+30,cv[0]['y']+90); sa.wait_for_timeout(500)
    rows=[r for r in grid_rows(sa) if any(isinstance(v,(int,float)) and v>1000 for v in r.values())]
    vals=[sorted({int(v) for v in r.values() if isinstance(v,(int,float)) and v>1000}) for r in rows]
    want=sorted((int(r['am_income']),int(r['am_inhabit'])) for r in pay)
    ok=len(rows)==5 and all(any(set(w)<=set(v) for v in vals) for w in want)
    print('명세서 배당 줄',len(rows),'소득세·지방세 5명 모두 있음',ok, '칸',list(rows[0]) if rows else None)
    if not ok: raise SystemExit('다름 — 마감 안 누름')
    sa.get_by_role('button',name='마감',exact=True).click(); sa.wait_for_timeout(2500)
    print('마감 창',dlg(sa)); sa.screenshot(path=os.path.join(D,'l6b.png'))
