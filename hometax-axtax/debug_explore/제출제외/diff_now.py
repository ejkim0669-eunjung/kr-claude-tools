# 읽기만: 첫 백업 ↔ 지금 장부, 모든 칸 비교 + 백업 없는 줄의 카드 응답(no_except)
import sys,json,glob
sys.path.insert(0,r'C:\hometax-axtax'); sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
import axtax_common as cm, wehago_except3_axtax as X, datetime
no=int(sys.argv[1]); base=sorted(glob.glob(rf'C:\hometax-axtax\debug_explore\제출제외\수정전_{no:03d}_*.json'))[0]
old={r['sq_acttax2']:r for r in json.load(open(base,encoding='utf-8')) if r.get('da_date')}
t=X.targets({no})[0]
with sync_playwright() as p:
    ctx=p.chromium.connect_over_cdp(cm.CDP).contexts[0]
    with X.B.open_sa(ctx,cm.wehago_main(ctx),t[2],t[1]) as sa:
        X.shut(sa); X.slip_screen(sa)
        g=[r for r in X.W.show_period(sa,'0101',f'{datetime.date.today():%m%d}') if r.get('da_date')]
json.dump(g,open(rf'C:\hometax-axtax\debug_explore\제출제외\지금_{no:03d}.json','w',encoding='utf-8'),ensure_ascii=False)
new={r['sq_acttax2']:r for r in g}
print(base[-24:],'줄',len(old),len(new),'없어짐',len(set(old)-set(new)),'새로',len(set(new)-set(old)))
import collections; C=collections.Counter()
rec={l.split(',')[1]:l.split(',')[3].strip() for l in open(rf'C:\hometax-axtax\debug_explore\제출제외\저장기록_{no:03d}.csv',encoding='utf-8')}
for k,r in new.items():
    if k not in old: continue
    d={c:(old[k].get(c),r.get(c)) for c in r if old[k].get(c)!=r.get(c) and c not in('dt_time','dt_modify','mn_sum_dae','mn_sum_cha','slipcolor')}
    if d: C[tuple(sorted(d))]+=1; print(k,r['da_date'],r['no_acct'],r['nm_acctit'],r['nm_trade'],'기록' if str(k) in rec else '기록없음',d)
print(C)
