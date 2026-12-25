# 읽기만: 회사별 '계정 × 유형' 을 기준기간(신고회사 1~9월, 나머지 1~6월)과 점검기간으로 나눠 비교 (2026-12-25)
import json,glob,re,os,sys,collections
sys.stdout.reconfigure(encoding="utf-8")
H=os.path.dirname(os.path.abspath(__file__)); prot=set(json.load(open(H+"/신고회사.json")))
only={int(x) for x in sys.argv[1:]}
for f in sorted(glob.glob(H+"/줄_*.json"),key=lambda x:int(re.search(r"_(\d+)",x)[1])):
    d=json.load(open(f,encoding="utf-8")); i=d["idx"]; rows=next(iter(d["items"].values()),[])
    if only and i not in only: continue
    lo="20261001" if i in prot else "20260701"
    T=collections.defaultdict(lambda:[collections.Counter(),collections.Counter()])
    for r in rows:
        if r["ty_jungstat"]!="2" or str(r["da_sbook"])>"20261130": continue
        T[(r["nm_acctit_cha"], "과세" if r["_biz"] in("일반","법인") and int(r.get("mn_vat") or 0) else "간이면세")][str(r["da_sbook"])>=lo][r["ty_mth2"]]+=1
    hit=[]
    for k,(a,b) in T.items():
        if not b: continue
        ra=a["57"]/max(1,sum(a.values())); rb=b["57"]/sum(b.values())
        if not a or abs(ra-rb)>.25: hit.append((k,dict(a),dict(b)))
    if hit:
        print(i,d["kind"],"신고" if i in prot else "")
        for h in hit: print("   ",*h)
