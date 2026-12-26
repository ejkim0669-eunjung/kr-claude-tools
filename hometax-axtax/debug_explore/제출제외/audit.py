# 읽기만: 회사마다 새로 읽어 승인 엑셀 두 개(제출제외·접대비 적요코드)·카드·740 코드가 실제 장부와 같은지 + 첫 백업과 비교해 딴 것이 안 바뀌었는지.  audit.py 32 6 4-1 [--nocode]
import sys,json,glob,re,datetime,collections as C
sys.path.insert(0,r'C:\hometax-axtax'); sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import axtax_common as cm, wehago_except3_axtax as X, wehago_entcode_axtax as E
D=r'C:\hometax-axtax\debug_explore\제출제외'; DT=r'C:\Users\admin\Desktop'
S3=rf'{DT}\명세서제출제외_2026_미리보기_20261224.xlsx'; SE=rf'{D}\승인본\Desktop\접대비_적요코드_2026_미리보기_20261225.xlsx'
def base(no,sub):
    f=glob.glob(rf'{D}\적요전_{no:03d}_{sub}_*.json')
    if not sub: f+=glob.glob(rf'{D}\수정전_{no:03d}_*.json')+glob.glob(rf'{D}\카드전_{no:03d}_*.json')
    st=lambda p: re.search(r'(\d{8}_\d{6})\.json$',p)
    f=sorted((p for p in f if st(p)),key=lambda p: st(p)[1]); return f[0] if f else None
def check(no,sub,sa,name,codes):
    h=re.search(r'(\d{4})\.(\d\d)\.(\d\d)\s*~',sa.locator('body').inner_text()[:300])
    if h[1]!=str(X.Y): raise SystemExit('기수 '+h[0])
    X.slip_screen(sa); g=X.W.show_period(sa,h[2]+h[3],f'{datetime.date.today():%m%d}')
    json.dump(g,open(rf'{D}\점검_{no:03d}_{sub}.json','w',encoding='utf-8'),ensure_ascii=False)
    at={str(r['sq_acttax2']):i for i,r in enumerate(g) if r.get('da_date')}; now={k:g[i] for k,i in at.items()}
    w3={} if sub else X.approved(S3,no); we={k:v[0] for k,v in E.approved(SE,no,sub,'02').items()}
    log={}
    try: log={x.split(',')[1]:x.strip().split(',')[3] for x in open(rf'{D}\저장기록_{no:03d}.csv',encoding='utf-8')} if not sub else {}
    except FileNotFoundError: pass
    b=base(no,sub); old={str(r['sq_acttax2']):r for r in json.load(open(b,encoding='utf-8')) if r.get('da_date')} if b else {}
    msg=[]
    m3=[(k,now.get(k,{}).get('da_date'),now.get(k,{}).get('no_acct')) for k in w3 if k not in now or str(now[k]['nm_cardgb'])!='3']
    ex=[(k,r['da_date'],r['no_acct'],r['nm_acctit']) for k,r in now.items() if k in old and str(r['nm_cardgb'])=='3'!=str(old[k]['nm_cardgb']) and k not in w3]
    exl=[x for x in ex if x[0] not in log]
    me=[(k,now.get(k,{}).get('da_date'),now.get(k,{}).get('cd_remark')) for k,c in we.items() if k not in now or now[k]['cd_remark']!=c or not E.STD[c].search(str(now[k]['nm_remark']))]
    xe=[(k,r['da_date'],r['no_acct'],r['nm_acctit']) for k,r in now.items() if k in old and k not in we and (r['cd_remark'],r['nm_remark'])!=(old[k]['cd_remark'],old[k]['nm_remark'])]
    ks=('da_date','no_acct','ty_gubn','cd_acctit','nm_trade','cd_trade','mn_bungae1','mn_bungae2')
    ch=[(k,old[k]['da_date'],old[k]['no_acct'],[c for c in ks if old[k][c]!=now[k][c]] if k in now else '없어짐') for k in old if k not in now or any(old[k][c]!=now[k][c] for c in ks)]
    card=C.Counter((old[k]['yn_card'],now[k]['yn_card'],now[k]['nm_acctit']) for k in old if k in now and old[k]['yn_card']!=now[k]['yn_card'])
    add=[(r['da_date'],r['no_acct']) for k,r in now.items() if k not in old] if old else []
    print(f"## {no}-{sub} {name} | 제출제외 {len(w3)} 안된줄 {m3} 계획밖 {ex if len(ex)<4 else len(ex)}(기록에 없음 {len(exl)}) | 적요코드 {len(we)} 안된줄 {len(me)} {me[:5]} 딴줄 적요바뀜 {xe[:5]} | 내용바뀜 {len(ch)} {ch[:8]} | 카드표시 {dict(card)} | 새 줄 {len(add)} {add[:4]} | 기준 {b and b[-20:]}",flush=True)
    if codes and w3:
        sa.route('**/*',lambda r: r.continue_() if r.request.method in('GET','OPTIONS','HEAD') else r.abort()); bad=[]; n=0
        for k,c in w3.items():
            if k in at and str(now[k]['nm_cardgb'])=='3':
                for z in range(3):
                    try: _,got=X.open_popup(sa,at[k],int(k),'2'); X.close_popup(sa); break
                    except Exception as e: err=str(e)[:60]; X.close_popup(sa)
                else: got='못읽음 '+err
                n+=1; 
                if got!=c: bad.append((k,now[k]['da_date'],c,got))
        print(f"   {no} 제외코드 되읽기 {n} 다름 {bad}",flush=True)
if __name__=='__main__':
    codes='--nocode' not in sys.argv
    with sync_playwright() as p:
        ctx=p.chromium.connect_over_cdp(cm.CDP,timeout=90000).contexts[0]; m=cm.wehago_main(ctx)
        for a in [x for x in sys.argv[1:] if x[0]!='-']:
            no,sub=(list(map(int,a.split('-')))+[0])[:2]; t=X.targets({no})[0]
            for z in range(2):
                c=X.B.open_sa(ctx,m,t[2],t[1],pick=sub-1 if sub else None)
                try:
                    with X.lock(): sa=c.__enter__()
                    try: X.shut(sa); X.right_firm(sa,t[1]); check(no,sub,sa,t[1],codes)
                    finally: c.__exit__(None,None,None)
                    break
                except (Exception,SystemExit) as e: print('!!',a,'실패',str(e)[:200],flush=True)
