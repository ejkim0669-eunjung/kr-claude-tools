# 읽기만: 점검기간 후보 줄을 (계정·업종·유형·국세청공제)로 묶어 보기, 금액 안 찍음
import json,glob,re,sys,collections
import check as C
sys.stdout.reconfigure(encoding="utf-8")
want=[int(x) for x in sys.argv[1:]]; prot=set(json.load(open(C.H+"/신고회사.json")))
for i in want:
    d=json.load(open(f"{C.H}/줄_{i}.json",encoding="utf-8")); rows=next(iter(d["items"].values()),[])
    c=collections.Counter()
    for r,p in C.judge(rows,"20261001" if i in prot else "20260701","20261130"):
        for x in p: c[(x,r["ty_mth2"],"국공"+str(r.get("ty_gongjea")),r["_biz"],r["nm_acctit_cha"],(r.get("bizcate") or "")[:14],r["nm_trade"][:14])]+=1
    print("==",i); [print(n,*k,sep=" | ") for k,n in sorted(c.items(),key=lambda z:(z[0][0],-z[1]))]
