# 잘못 표시된 한 줄(회사번호 줄번호 MMDD)을 1.해당사항없음으로. 인자 go 없으면 요청을 막고 모양만 봄
import sys,json,re
from urllib.parse import parse_qs
sys.path.insert(0,r'C:\hometax-axtax'); sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import axtax_common as cm, wehago_except3_axtax as X
no,sq,md,go=int(sys.argv[1]),sys.argv[2],sys.argv[3],'go' in sys.argv
t=X.targets({no})[0]
with sync_playwright() as p:
    ctx=p.chromium.connect_over_cdp(cm.CDP).contexts[0]
    with X.B.open_sa(ctx,cm.wehago_main(ctx),t[2],t[1]) as sa:
        X.shut(sa); X.slip_screen(sa); g=X.W.show_period(sa,md,md)
        seen=[]
        def guard(r):
            q=r.request
            if q.method in('GET','OPTIONS','HEAD'): return r.continue_()
            d={k:v[0] for k,v in parse_qs(q.post_data or '',keep_blank_values=True).items()}
            ok=go and q.method in('PUT','DELETE') and f'/sabk0102/card/{sq}/' in q.url and (q.method=='DELETE' or d.get('nm_cardgb')=='1')
            seen.append((q.method,q.url.split('?')[0][-40:],{k:d.get(k) for k in('nm_cardgb','no_except','da_date')},'보냄' if ok else '막음')); r.continue_() if ok else r.abort()
        sa.route('**/*',guard)
        i=[i for i,r in enumerate(g) if str(r.get('sq_acttax2'))==sq][0]; print('줄',i,g[i]['nm_acctit'],g[i]['nm_remark'],g[i]['nm_cardgb'])
        sa.evaluate(f"()=>{{const g=Grids.getActiveGrid();g.setCurrent({{dataRow:{i},column:'gj_gubun'}})}}"); sa.wait_for_timeout(1500)
        xy=sa.evaluate(X.CELL,i); sa.locator('#sabk0102GridTop').click(position={'x':xy[0],'y':xy[1]}); sa.wait_for_timeout(1500)
        assert sa.evaluate('()=>Grids.getActiveGrid().getCurrent().dataRow')==i
        box=sa.locator('#nm_cardgb').locator("xpath=ancestor::div[contains(@class,'LS_ngh_select2')]").locator('.fakeinput'); print('구분 칸',box.count(),box.count() and box.inner_text())
        sa.screenshot(path=r'C:\hometax-axtax\debug_explore\제출제외\되돌림1.png')
        box.click(timeout=4000); sa.wait_for_timeout(400); sa.keyboard.type('1'); sa.wait_for_timeout(400); sa.keyboard.press('Enter'); sa.wait_for_timeout(2500)
        sa.screenshot(path=r'C:\hometax-axtax\debug_explore\제출제외\되돌림2.png')
        print('창',[x.inner_text()[:200] for x in sa.locator(X.DLG).all()]); print(seen)
        if go:
            sa.unroute('**/*'); h=X.W.show_period(sa,md,md)
            print('재조회',[(r['nm_acctit'],r['nm_remark'],r['nm_cardgb'],r['gj_gubun']) for r in h if str(r.get('no_acct'))==str(g[i]['no_acct']) and r.get('da_date')==g[i]['da_date']])
