# 읽기만(저장 요청 전부 막음): 접대비 줄 적요 Code 칸에 01/10 을 쳐 보면 무엇이 나가는지
import sys,json,re
from urllib.parse import parse_qs
sys.path.insert(0,r'C:\hometax-axtax'); sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import axtax_common as cm, wehago_except3_axtax as X
no,acct,code=int(sys.argv[1]),sys.argv[2],sys.argv[3]
CELL=X.CELL.replace('w-120','0').replace("'gj_gubun'","'cd_remark'")
with sync_playwright() as p:
    ctx=p.chromium.connect_over_cdp(cm.CDP,timeout=90000).contexts[0]
    m=cm.wehago_main(ctx)
    if cm.is_login(m): raise SystemExit('위하고 로그인 화면 — 사람이 로그인')
    t=X.targets({no})[0]
    cmo=X.B.open_sa(ctx,m,t[2],t[1])
    with X.lock(): sa=cmo.__enter__()
    try:
        X.shut(sa); X.right_firm(sa,t[1]); X.slip_screen(sa)
        g=X.W.show_period(sa,'0101','1225')
        i,r=next((i,r) for i,r in enumerate(g) if r.get('da_date') and r['cd_acctit']==acct and str(r['no_exter2'])=='88' and not (r['cd_remark'] or '').strip())
        print(i,r['da_date'],r['nm_trade'],'|',r['nm_remark'])
        out=[]
        def guard(x):
            q=x.request
            if q.method in('GET','OPTIONS','HEAD'):
                if 'remark' in q.url.lower() or 'jukyo' in q.url.lower(): out.append(('GET',q.url[-160:]))
                return x.continue_()
            out.append((q.method,q.url.split('?')[0][-50:],{k:v[0][:1500] for k,v in parse_qs(q.post_data or '').items()})); x.abort()
        sa.route('**/*',guard)
        sa.evaluate(f"()=>Grids.getActiveGrid().setCurrent({{dataRow:{i},column:'cd_remark'}})"); X.settle(sa)
        xy=sa.evaluate(CELL,i); print('칸',xy)
        sa.locator('#sabk0102GridTop').click(position={'x':xy[0],'y':xy[1]}); X.settle(sa)
        cur=sa.evaluate("()=>Grids.getActiveGrid().getCurrent()"); print({k:cur[k] for k in('dataRow','fieldName')})
        if cur['dataRow']!=i: raise SystemExit('커서')
        sa.keyboard.type(code,delay=60); sa.wait_for_timeout(600)
        sa.screenshot(path=rf'C:\hometax-axtax\debug_explore\제출제외\적요_{no}_{acct}_1.png')
        sa.keyboard.press('Enter'); sa.wait_for_timeout(2000)
        sa.screenshot(path=rf'C:\hometax-axtax\debug_explore\제출제외\적요_{no}_{acct}_2.png')
        n=sa.evaluate(f"()=>Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
        print('바뀐 칸',{k:(r.get(k),n.get(k)) for k in n if n.get(k)!=r.get(k)})
        print('창',[d.inner_text()[:600] for d in sa.locator(X.DLG).all()])
        for o in out: print(o)
    finally: cmo.__exit__(None,None,None)
