# 읽기만: 첫 백업 기준 계획 ↔ 지금 표시, 되읽지 않은 줄의 코드
import sys,json,glob,datetime
sys.path.insert(0,r'C:\hometax-axtax'); sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import axtax_common as cm, wehago_except3_axtax as X
no=int(sys.argv[1]); D=r'C:\hometax-axtax\debug_explore\제출제외'
base=sorted(glob.glob(rf'{D}\수정전_{no:03d}_*.json'))[0]
g0=[r for r in json.load(open(base,encoding='utf-8')) if r.get('da_date')]
firm,every=X.learn(glob.glob(rf'{D}\*_{X.Y-1}.json'))
want={x[3]['sq_acttax2']:x[1] for x in X.plan(g0,firm[no],every) if x[0].startswith('표시')}
seen={l.split(',')[1] for l in open(rf'{D}\저장기록_{no:03d}.csv',encoding='utf-8') if l.split(',')[0]>'20261224_1950' or l.split(',')[0].startswith('20261224_194803')}
t=X.targets({no})[0]
with sync_playwright() as p:
    ctx=p.chromium.connect_over_cdp(cm.CDP, timeout=90000).contexts[0]
    cmo=X.B.open_sa(ctx,cm.wehago_main(ctx),t[2],t[1])
    with X.lock(): sa=cmo.__enter__()
    with X.contextlib.closing(type('C',(),{'close':lambda s: cmo.__exit__(None,None,None)})()):
        X.shut(sa); X.right_firm(sa,t[1]); X.slip_screen(sa); g=[r for r in X.W.show_period(sa,'0101',f'{datetime.date.today():%m%d}')]
        at={r['sq_acttax2']:i for i,r in enumerate(g) if r.get('da_date')}; old={r['sq_acttax2']:r for r in g0}
        now={k for k,i in at.items() if str(g[i]['nm_cardgb'])=='3' and str(old[k]['nm_cardgb'])!='3'}
        print('계획',len(want),'지금 새로 3',len(now),'빠짐',len(set(want)-now),'계획 밖',[(k,g[at[k]]['da_date'],g[at[k]]['nm_acctit']) for k in now-set(want)])
        print('줄',len(old),len(at),'내용 바뀜',sum(not X.same(old[k],g[at[k]]) for k in old if k in at))
        sa.route('**/*',lambda r: r.continue_() if r.request.method in('GET','OPTIONS','HEAD') else r.abort())
        L=[k for k in want if str(k) not in seen and k in now]; bad=[]
        for k in L:
            X.settle(sa); _,c=X.open_popup(sa,at[k],k,'2'); sa.wait_for_timeout(500); X.close_popup(sa)
            if c!=want[k]: bad.append((k,want[k],c))
        print('추가 되읽기',len(L),'다름',bad)
