import json,sys,re,collections
sys.stdout.reconfigure(encoding="utf-8")
R=json.load(open("규칙판정.json",encoding="utf-8")); W=set(map(int,sys.argv[1].split(",")))
D={}
def hist(i,nm,lo):
    if i not in D: D[i]=next(iter(json.load(open(f"줄_{i}.json",encoding="utf-8"))["items"].values()),[])
    return dict(collections.Counter((x["ty_mth2"],x["cd_acctit_cha"]) for x in D[i] if x["ty_jungstat"]=="2" and (x["bisocial_no"],x["nm_trade"])==nm and str(x["da_sbook"])<lo))
prot=set(json.load(open("신고회사.json")))
c=collections.OrderedDict()
for r in R:
    if r["idx"] in W and (r["ty_mth2"]!="3" or r["ty_jungstat"]!="2" or "--all" in sys.argv):
        k=(r["idx"],r["bisocial_no"],r["nm_trade"],r["ty_mth2"],r["cd_acctit_cha"],r["ty_jungstat"]); c.setdefault(k,[]).append(r)
for k,v in sorted(c.items(),key=lambda x:(x[0][0],-len(x[1]))):
    r=v[0]; h=hist(k[0],(k[1],k[2]),"20261001" if k[0] in prot else "20260701")
    print(k[0],len(v),k[2][:16],"|",(r.get("bizcate") or "")[:14],r["_biz"],"|",k[3],k[4],re.sub(r"\s","",r["nm_acctit_cha"] or "")[:10],"부0" if not any(int(x.get("mn_vat") or 0) for x in v) else "","st"+k[5] if k[5]!="2" else "","|",";".join(f"{a}/{b}:{n}" for (a,b),n in h.items()),"|","/".join(sorted({p.split("(")[0] for x in v for p in x["p"]}))[:30])
