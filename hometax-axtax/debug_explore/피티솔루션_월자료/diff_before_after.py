import json,sys,collections
sys.stdout.reconfigure(encoding="utf-8"); S=sys.argv[1]
def g(p):
    o=collections.defaultdict(list)
    for r in json.load(open(p,encoding="utf-8")):
        if r.get("da_date"): o[(str(r["da_date"])[4:],int(r["no_acct"]))].append((str(r["ty_gubn"]),r["cd_acctit"],str(r["cd_trade"] or "").strip().lstrip("0"),(r["nm_trade"] or "").strip(),int(r["mn_bungae1"] or 0),int(r["mn_bungae2"] or 0),(r["nm_remark"] or "").strip()))
    return {k:sorted(v) for k,v in o.items()}
a,b=g(S+"/slip_1101.json"),g(S+"/after/slip_1101.json")
exp={("1130",11),("1130",25),("1130",24),("1109",1),("1204",2),("1105",1),("1112",2),("1117",3),("1124",1),("1102",3),("1112",1)}
ch={k for k in a if a[k]!=b.get(k)}; new=set(b)-set(a)
print("바뀐 전표",len(ch),"예정과 같음" if ch==exp else f"★차이 {ch^exp}","| 새 전표",sorted(new),"| 없어진 전표",set(a)-set(b))
print("차대 다른 전표",[k for k,v in b.items() if any(x[0] in"34" for x in v) and sum(x[4] for x in v)!=sum(x[5] for x in v)])
for k in sorted(ch): print(k,b[k])
print("12월 급여 전표",[k for k,v in b.items() if k[0]>="1201" and any("급여등지급" in x[6] for x in v)])
