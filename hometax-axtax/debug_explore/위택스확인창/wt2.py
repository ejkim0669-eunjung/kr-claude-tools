import sys, argparse, time
sys.path.insert(0, r'C:\hometax-axtax'); sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import wetax_tax_cert_axtax as w
from axtax_common import CDP, Laps
# 다른 프로그램이 확인창을 자동 취소하므로 위택스 탭 안에서 답함. 승인받은 '발급 신청'·주소 안내만 예, 나머지 confirm 은 아니오.
STUB="""(()=>{const log=m=>{const a=JSON.parse(sessionStorage.__m||'[]');a.push(String(m));sessionStorage.__m=JSON.stringify(a)};
window.alert=m=>{log(m)};window.confirm=m=>{log(m);return /발급 ?신청 ?하시겠|주소/.test(String(m))}})()"""
FIRMS=[('주식회사 도화기술','745-86-01353'),('주식회사 피티솔루션','220-87-89269')]
ORG='서울특별시 강남구'
def hist(pg):
    return pg.evaluate("""()=>{const t=[...document.querySelectorAll('table')].find(t=>t.offsetParent&&t.innerText.includes('민원상태'));return [...t.querySelectorAll('tbody tr')].filter(r=>r.offsetParent).slice(0,5).map(r=>r.innerText.trim().replace(/\\s+/g,' '))}""")
with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(CDP,timeout=20000).contexts[0]
    pg=[x for x in c.pages if 'wetax.go.kr' in x.url and '/wpdf/' not in x.url][0]
    pg.add_init_script(STUB); pg.on('dialog',lambda d:None)
    M=lambda: pg.evaluate("()=>JSON.parse(sessionStorage.__m||'[]')")
    today=time.strftime('%Y-%m-%d')
    pg.goto(w.HIST); pg.wait_for_timeout(4000); have=' / '.join(hist(pg))
    for n,b in FIRMS:
        print('#####',n,flush=True)
        if n in have and today in have: print('오늘 접수분 이미 있음 — 다시 신청 안 함'); continue
        a=argparse.Namespace(name=n,biz=b,addr='역삼',sido='서울특별시',sgg='강남구',tel=sys.argv[1],y1='2026',y2='2026',taxes=None)
        try:
            pg.goto(w.GUIDE); pg.wait_for_timeout(2000); pg.bring_to_front(); pg.evaluate("()=>{sessionStorage.__m='[]'}")
            w.one(c,pg,a,[],Laps(),'preview')
            tp,rows,org=w.form_state(pg); assert tp['name']==n and '역삼' in tp['addr'] and rows and all(ORG in r for r in rows) and org==ORG, (tp,org)
            k=len(M()); pg.locator('#btnTxtCtfdIssu').click()
            for _ in range(60):
                pg.wait_for_timeout(1000)
                try:
                    if any('완료' in m for m in M()[k:]): break
                except Exception: pass
            print('알림',M()[k:],flush=True); pg.wait_for_timeout(2000)
        except Exception as e: print('[멈춤]',str(e)[:300],flush=True)
    pg.goto(w.HIST); pg.wait_for_timeout(4000); print('신청내역',*hist(pg),sep='\n  ',flush=True)
    for n,_ in FIRMS:
        try: w.save_pdf(c,pg,n,ORG,today,[])
        except Exception as e: print('[PDF]',n,str(e)[:300],flush=True)
