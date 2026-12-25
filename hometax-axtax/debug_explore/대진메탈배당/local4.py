# SWTA0112 귀속 12·지급 7~12 고르고 '조회' → 결과 기록. 저장·마감 안 누름. 탭 열어 둠
import sys,os,json
sys.path.insert(0,r'C:\hometax-axtax')
from wehago_interest_wht_axtax import *
D=os.path.dirname(os.path.abspath(__file__))
def period(sa):
    pick=lambda left,m:(sa.mouse.click(left+33,189),sa.wait_for_timeout(1200),sa.mouse.click(left+6,201.6+24*(m-.5)),sa.wait_for_timeout(1000))
    read=lambda: ev(sa,"()=>[...document.querySelectorAll('div')].filter(e=>{const b=e.getBoundingClientRect();return b.top>=174&&b.top<=178&&b.left>150&&b.left<670&&/^\\d{2,4}$/.test(e.innerText.trim())&&!e.children.length}).map(e=>e.innerText.trim())")
    pick(242,12); print('귀속 뒤',read())
    return pick,read
if __name__=='__main__':
  with sync_playwright() as p:
    c=p.chromium.connect_over_cdp(CDP).contexts[0]; sa=open_firm(c,'대진메탈')
    L=[]
    def h(r):
        if 'swta0112' in r.url.lower():
            try: L.append((r.request.method,r.url,r.json()))
            except Exception: pass
    go(sa,'SWTA0112',first=True); sa.on('response',h)
    pick,read=period(sa); sa.screenshot(path=os.path.join(D,'l4a.png'))
    if read()!=['2026','12','2026','07','2026','12']: raise SystemExit(f'기간 {read()} — 조회 안 함(탭 열어 둠)')
    sa.get_by_role('button',name='조회',exact=True).click(); sa.wait_for_timeout(3500)
    json.dump(L,open(os.path.join(D,'local_조회.json'),'w',encoding='utf-8'),ensure_ascii=False)
    for m,u,j in L: print(m,u.split('?')[0][-50:],u.split('?')[-1][-160:],type(j).__name__,len(j))
    print('창',dlg(sa)); sa.screenshot(path=os.path.join(D,'l4b.png'))
