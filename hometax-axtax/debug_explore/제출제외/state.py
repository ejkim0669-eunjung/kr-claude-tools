# 읽기만: 지금 장부 읽어 저장 + 카드 줄 상태를 앞 자료와 비교
import sys,json,collections,datetime
sys.path.insert(0,r'C:\hometax-axtax'); sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import axtax_common as cm, wehago_except3_axtax as X
with sync_playwright() as p:
    ctx=p.chromium.connect_over_cdp(cm.CDP,timeout=90000).contexts[0]
    for no in map(int,sys.argv[1].split(',')):
        t=X.targets({no})[0]
        try:
            cmo=X.B.open_sa(ctx,cm.wehago_main(ctx),t[2],t[1])
            with X.lock(): sa=cmo.__enter__()
            try:
                X.shut(sa); print(no,repr(sa.locator('body').inner_text()[:45])); X.right_firm(sa,t[1]); X.slip_screen(sa)
                g=[r for r in X.W.show_period(sa,'0101',f'{datetime.date.today():%m%d}') if r.get('da_date')]
            finally: cmo.__exit__(None,None,None)
        except (Exception,SystemExit) as e: print(no,'실패',str(e)[:150]); continue
        json.dump(g,open(rf'C:\hometax-axtax\debug_explore\제출제외\지금_{no:03d}.json','w',encoding='utf-8'),ensure_ascii=False)
        old=X.loose(json.load(open(rf'C:\hometax-axtax\debug_explore\장부점검\자료\{no:03d}.json',encoding='utf-8'))['gl']); new={r['sq_acttax2']:r for r in g}
        print(no,'줄',len(g),'전에 풀림',len(old),'→ 지금',collections.Counter((lambda n:(n['nm_acctit'],n['yn_card'],n['nm_cardgb'],n['no_exter2'],n['user_id'],str(n['dt_modify'])[:16]) if n else '줄 없음')(new.get(r['sq_acttax2'])) for r in old).most_common(6),'지금 풀림',len(X.loose(g)),flush=True)
