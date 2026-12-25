import json,glob,re,sys,collections
sys.stdout.reconfigure(encoding="utf-8")
S={}
for f in glob.glob("줄_*.json"):
    d=json.load(open(f,encoding="utf-8")); r=next(iter(d["items"].values()),[])
    S[d["idx"]]=(d["name"],{(x["da_sbook"],x["sq_sbook"],x["mn_total"],x["nm_trade"]) for x in r},{k:v for k,v in d.items() if k!="items"})
k=sorted(S)
for a in k:
    for b in k:
        if a<b and S[a][1]&S[b][1]: print(a,S[a][0],b,S[b][0],len(S[a][1]&S[b][1]),len(S[a][1]),len(S[b][1]))
for i in (74,89): print(S[i][2])
