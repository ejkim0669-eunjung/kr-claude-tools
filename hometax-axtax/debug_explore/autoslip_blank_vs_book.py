# 읽기만(브라우저 안 씀): 자동전표 빈 코드 줄 ↔ 장부(gl) 현재 상태. 2026-12-25
# ★명단이 다르다: 자동전표 = 김은정 부가세신고 거래처.xlsx, 장부 도구 = 김은정 담당거래처.xlsx → 번호 말고 사업자번호+상호로 맞춘다
import json,glob,os,sys,re,time,collections
sys.stdout.reconfigure(encoding='utf-8'); sys.path.insert(0,os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import wehago_autoslip_send_axtax as A, wehago_trade_code_axtax as T, wehago_book_check_axtax as B
H=os.path.dirname(os.path.abspath(__file__)); AT={n:(i,b) for i,_,n,b in A.load_targets(set())}
BK=[(no,s,name,re.sub(r'\D','',str(biz)),f) for no,s,name,biz,f in B.entries(B.load_targets(None))]
NEED={"미수금":"120","미지급금":"253","외상매출금":"108","외상매입금":"251"}; tot=collections.Counter(); rows_arg=[]
for l in open(sorted(glob.glob(H+'/autoslip_빈코드_*.jsonl'))[-1],encoding='utf-8'):
    d=json.loads(l); n,biz=AT[d['name']]; R=[r for r in d['rows'] if r['sang'] in NEED]
    m=[x for x in BK if x[3]==biz]
    if len(m)>1: m=[x for x in m if A.norm(x[2])==A.norm(d['name'])] or m
    if len(m)!=1: print('자동',n,'→ 장부 명단',[(x[0],x[1]) for x in m],'하나로 못 맞춤, 빈 줄',len(R)); tot['못 맞춤']+=len(R); continue
    no,s,name,_,f=m[0]; rows_arg.append(no); g=H+f'/채권채무코드/전체빈줄/gl_{no:03d}{s}.json'
    fresh=os.path.exists(g) and time.strftime('%Y%m%d%H%M',time.localtime(os.path.getmtime(g)))>='202612251712'
    if not fresh or any(x in name for x in B.DUP_ONLY): print(f'자동{n}→장부{no}{s} 새로 읽은 장부 없음'+(' (한미: 코드 걸기 제외)' if any(x in name for x in B.DUP_ONLY) else ''),'빈 줄',len(R)); tot['안읽음']+=len(R); continue
    pool=collections.defaultdict(list)
    for x in json.load(open(g,encoding='utf-8')): pool[str(x['da_date']),x['cd_acctit'][:3],int(T.amt(x))].append(x)
    c=collections.Counter()
    for r in R:
        q=pool.get((r['d'],NEED[r['sang']],int(r['dep'] or r['wd'])),[]); b=[x for x in q if T.blank(x)]
        k='장부에도 빈칸' if q and len(b)==len(q) else '장부엔 코드 있음' if q and not b else '섞임' if q else '같은 줄 못 찾음'
        c[k]+=1; c['(빈칸 중 12/22 이후)']+= k=='장부에도 빈칸' and r['d']>='20261222'
    tot+=c; print(f'자동{n}→장부{no}{s}',len(R),dict(c))
print('합',dict(tot)); print('장부 번호',','.join(map(str,sorted(set(rows_arg)))))
