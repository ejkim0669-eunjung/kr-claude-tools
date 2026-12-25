# 쓰기: 아이러브안과 원장님(95200) 카드 자동전표 중 거래처코드 빈 6줄 → 740 원장님 (사용자 승인 2026-12-24)
import sys,json,datetime
sys.path.insert(0,r'C:\hometax-axtax'); sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import axtax_common as cm, wehago_except3_axtax as X, wehago_trade_code_axtax as T
OK={(20260108,18),(20260122,34),(20260703,22),(20260710,18),(20260714,15),(20260915,2)}
D=r'C:\hometax-axtax\debug_explore\제출제외'
with sync_playwright() as p:
    ctx=p.chromium.connect_over_cdp(cm.CDP,timeout=90000).contexts[0]; t=X.targets({85})[0]
    cmo=X.B.open_sa(ctx,cm.wehago_main(ctx),t[2],t[1])
    with X.lock(): sa=cmo.__enter__()
    try:
        X.shut(sa); X.right_firm(sa,t[1])
        if '2026.01.01' not in sa.locator('body').inner_text()[:300]: raise SystemExit('올해 기수가 아님')
        X.slip_screen(sa); end=datetime.date.today()
        g=X.W.show_period(sa,'0101',f'{end:%m%d}')
        json.dump(g,open(rf'{D}\코드전_085_{datetime.datetime.now():%H%M%S}.json','w',encoding='utf-8'),ensure_ascii=False)
        L=[r for r in g if r.get('da_date') and (int(r['da_date']),int(r['no_acct'])) in OK and r['cd_acctit']=='95200' and T.blank(r)]
        names={str(r['nm_trade']) for r in g if r.get('da_date') and str(r.get('cd_trade'))=='0000000740'}
        print('넣을 줄',len(L),'740 이름',names)
        if len(L)!=6 or names!={'원장님'}: raise SystemExit('조건이 다름 — 안 넣음')
        items=[dict(date=r['da_date'],no=r['no_acct'],acct=r['cd_acctit'],gubn=r['ty_gubn'],remark=r['nm_remark'],amt=T.amt(r),code='0000000740') for r in L]
        T.apply_all(sa,g,items,int(f'{end:%m%d}'),lambda m,**k: print('확인' if '확인' in m else m[-6:]),lambda o: print('넣음',o['date'],o['no'],flush=True))
        n={r['sq_acttax2']:r for r in sa.evaluate("()=>Grids.getActiveGrid().getDataProvider().getJsonRows(0,-1)") if r.get('da_date')}
        o={r['sq_acttax2']:r for r in g if r.get('da_date')}; me={r['sq_acttax2'] for r in L}
        skip=('dt_modify','user_id')
        print('줄',len(o),len(n),'넣은 줄',[(n[k]['cd_trade'],n[k]['nm_trade']) for k in me],'다른 줄 바뀜',[k for k in o if k not in me and (k not in n or not X.same(o[k],n[k]))],'넣은 줄의 다른 칸',[(k,c) for k in me for c in('da_date','no_acct','ty_gubn','cd_acctit','nm_remark','mn_bungae1','mn_bungae2') if o[k][c]!=n[k][c]])
    finally: cmo.__exit__(None,None,None)
