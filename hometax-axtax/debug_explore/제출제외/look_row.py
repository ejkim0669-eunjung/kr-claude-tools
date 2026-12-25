import sys
sys.path.insert(0,r'C:\hometax-axtax'); sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import axtax_common as cm, wehago_except3_axtax as X
no,md,word=int(sys.argv[1]),sys.argv[2],sys.argv[3]; t=X.targets({no})[0]
with sync_playwright() as p:
    ctx=p.chromium.connect_over_cdp(cm.CDP, timeout=90000).contexts[0]
    with X.B.open_sa(ctx,cm.wehago_main(ctx),t[2],t[1]) as sa:
        X.shut(sa); X.slip_screen(sa); g=X.W.show_period(sa,md,md)
        sa.route('**/*',lambda q: q.continue_() if q.request.method in('GET','OPTIONS','HEAD') else q.abort())
        for i,r in enumerate(g):
            if word in str(r.get('nm_trade')) and X.debit(r):
                print(i,r['nm_acctit'],r['nm_trade'],r['yn_card'],r['nm_cardgb'],r['gj_gubun'],r['ty_mark'])
                X.settle(sa); sa.evaluate(f"()=>{{const g=Grids.getActiveGrid();g.setCurrent({{dataRow:{i},column:'gj_gubun'}})}}"); X.settle(sa)
                xy=sa.evaluate(X.CELL,i); sa.locator('#sabk0102GridTop').click(position={'x':xy[0],'y':xy[1]}); X.settle(sa)
                print([(e.inner_text()[:30],e.locator('input').first.get_attribute('id')) for e in sa.locator("div[class*=LS_ngh_select2]:visible").all()])
                sa.screenshot(path=rf'C:\hometax-axtax\debug_explore\제출제외\look.png')
