# ★마감: wehago_wht_half --close 를 기간 재시도와 함께 돌리고, 마감 전후 부표(C24·C30)·A60 대조
import sys
sys.path.insert(0,r'C:\hometax-axtax')
import wehago_wht_half_axtax as H
sys.stdout.reconfigure(encoding='utf-8')
sp,q,seen=H.set_period,H.query,[]
def retry(sa,a,b):
    sa.wait_for_timeout(1500)
    for n in range(6):
        try: return sp(sa,a,b)
        except SystemExit:
            if n==5: raise
            sa.keyboard.press('Tab'); sa.wait_for_timeout(1200)
F=('num_incompay','am_totincom','am_incomrtntax')
val=lambda j,g,c:tuple(int(next(x for x in j[g] if x['cd_srctax']==c)[k] or 0) for k in F)
def query(*a):
    r=q(*a); j=r[0]; seen.append(j)
    if not (val(j,'grp1','A60')==val(j,'grp2','C24')==val(j,'grp2','C30')!=(0,0,0)): raise SystemExit(f'부표 ≠ A60 (조회 {len(seen)}번째) — 멈춤')
    return r
H.set_period,H.query=retry,query
sys.argv=['x','--firm','대진메탈','--from','7','--to','12','--close']
try: H.main()
finally: print('조회',len(seen),'번, 마감값',[j['header'].get('yn_close') for j in seen],'부표 전후 같음',len(seen)==2 and seen[0]['grp2']==seen[1]['grp2'])
