# 위하고 안 씀: 오늘 읽어 둔 적요전_ 자료로 제출제외 표시·딴 것 바뀜 점검 + 적요기록 ↔ 승인 엑셀
import sys,glob,json,collections as C
sys.path.insert(0,r'C:\hometax-axtax\debug_explore\제출제외'); from audit import *
for no in (16,17,32,72):
    f=sorted(glob.glob(rf'{D}\적요전_{no:03d}_0_*.json'))[-1]
    now={str(r['sq_acttax2']):r for r in json.load(open(f,encoding='utf-8')) if r.get('da_date')}
    B=sorted(glob.glob(rf'{D}\수정전_{no:03d}_*.json')+glob.glob(rf'{D}\카드전_{no:03d}_*.json'),key=lambda p:p[-20:]); old={str(r['sq_acttax2']):r for r in json.load(open(B[0],encoding='utf-8')) if r.get('da_date')} if B else {}
    w3=X.approved(S3,no); we={k:v[0] for k,v in E.approved(SE,no,0,'02').items()}
    ex=[(k,r['da_date'],r['nm_acctit']) for k,r in now.items() if k in old and str(r['nm_cardgb'])=='3' and str(old[k]['nm_cardgb'])!='3' and k not in w3]
    ks=('da_date','no_acct','ty_gubn','cd_acctit','nm_trade','nm_remark','cd_trade','mn_bungae1','mn_bungae2')
    ch=[(k,old[k]['da_date'],[c for c in ks if k in now and old[k][c]!=now[k][c]] or '없어짐') for k in old if k not in now or any(old[k][c]!=now[k][c] for c in ks)]
    log={x.split(',')[2]:x.strip().split(',')[4] for x in open(rf'{D}\적요기록_{no:03d}.csv',encoding='utf-8')}
    print(no,B and B[0][-24:],'제출제외',len(w3),'안 된 줄',[k for k in w3 if str(now.get(k,{}).get('nm_cardgb'))!='3'],'계획밖',ex[:4],'바뀜',len(ch),ch[:4],'새 줄',len(set(now)-set(old)) if old else '-','| 적요코드 승인',len(we),'저장기록',len(log),'기록이 승인과 다름',[k for k,c in log.items() if we.get(k)!=c],C.Counter(log.values()))
