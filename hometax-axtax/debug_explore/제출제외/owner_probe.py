# 읽기만(저장 요청 차단): 원장님·이사님 계정 줄에 카드 칸(yn_card)이 나오는지
import sys,re,collections,datetime
sys.path.insert(0,r'C:\hometax-axtax'); sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import axtax_common as cm, wehago_except3_axtax as X
with sync_playwright() as p:
    ctx=p.chromium.connect_over_cdp(cm.CDP,timeout=90000).contexts[0]; t=X.targets({85})[0]
    cmo=X.B.open_sa(ctx,cm.wehago_main(ctx),t[2],t[1])
    with X.lock(): sa=cmo.__enter__()
    try:
        X.shut(sa); X.right_firm(sa,t[1]); X.slip_screen(sa)
        g=X.W.show_period(sa,'0101',f'{datetime.date.today():%m%d}')
        O=[(i,r) for i,r in enumerate(g) if r.get('da_date') and X.OWNER.search(str(r['nm_acctit'])) and str(r['no_exter2']) in X.CARD]
        print('개인사용 자동전표',collections.Counter((r['cd_acctit'],r['nm_acctit'],r['no_exter2'],str(r['yn_card']),str(r['nm_cardgb']),'3만초과' if X.debit(r) else '이하/대변') for _,r in O))
        sa.route('**/*',lambda x:x.continue_() if x.request.method in('GET','OPTIONS','HEAD') else x.abort())
        seen=collections.Counter(); O=[(i,r) for i,r in O if X.debit(r)]
        def one(nm,**k): return next(((i,r) for i,r in enumerate(g) if r.get('da_date') and nm in str(r['nm_acctit']) and str(r['no_exter2'])=='88' and X.debit(r) and all(str(r[a])==v for a,v in k.items())),None)
        T=[('보험료',one('보험료',yn_card='1',nm_cardgb='1')),('복리',one('복리후생비',yn_card='1')),('원장',one('원장님')),('이사',one('이사님')),('기부',one('기부금')),('보험료2',one('보험료',yn_card='1',nm_cardgb='1'))]
        for nm,x in T:
            if not x: print(nm,'줄 없음'); continue
            X.pick_row(sa,x[0]); sa.wait_for_timeout(2500)
            c=sa.evaluate("()=>{const c=Grids.getActiveGrid().getCurrent();return [c.dataRow,c.column]}")
            ids=sa.evaluate("()=>[...document.querySelectorAll('input[id]')].filter(e=>/yn_|nm_card|card/i.test(e.id)).map(e=>e.id+':'+(e.offsetParent?'보임':'숨음'))")
            print(nm,x[0],c,x[1]['yn_card'],x[1]['nm_cardgb'],'gj',x[1].get('gj_gubun'),'칸',sa.locator('#yn_card').count(),ids); sa.screenshot(path=rf'C:\hometax-axtax\debug_explore\제출제외\개인사용_{nm}.png')
        X.settle(sa)
    finally: cmo.__exit__(None,None,None)
