# 화면 안 건드림: 건너뛴 줄이 겹친 일반전표가 무엇인지(백업 gen / 겹친전표_N.json)와 카드 화면 줄로 설명되는지
import json,os,sys,re,glob,collections
sys.stdout.reconfigure(encoding="utf-8"); BK=r"C:\hometax-axtax\백업\카드매입재전송_20261225"; H=os.path.dirname(os.path.abspath(__file__))
J=lambda p:json.load(open(p,encoding="utf-8")); T={(t["idx"],t["key"]):t for t in J(H+"/고칠줄.json")}
for f in sorted(glob.glob(H+"/건너뜀_*.json")):
    i=int(re.search(r"_(\d+)",f)[1]); s=J(f)
    if not s: continue
    if os.path.exists(f"{BK}/{i}_수정전.json"): gen=J(f"{BK}/{i}_수정전.json")["gen"]
    elif os.path.exists(f"{H}/겹친전표_{i}.json"): gen=[g for *_,gs in J(f"{H}/겹친전표_{i}.json") for g in gs]
    else: print(i,"읽은 일반전표 없음"); continue
    rows=next(iter(J(f"{H}/줄_{i}.json")["items"].values()))
    for k in s:
        t=T.get((i,k)); 
        if not t: continue
        g={json.dumps(x,sort_keys=True):x for x in gen if str(x["da_date"])==t["da"] and t["total"] in (int(float(x.get("mn_bungae1") or 0)),int(float(x.get("mn_bungae2") or 0)))}.values()
        c=[r for r in rows if str(r["da_sbook"])==t["da"] and int(r["mn_total"])==t["total"] and f"{r['da_sbook']}-{r['sq_sbook']}"!=k]
        print(i,k,t["nm"][:12],"| 카드",[(r["ty_mth2"],r["nm_trade"][:8]) for r in c],"| 일반전표",[(x["ty_gubn"],x["cd_acctit"],(x.get("nm_trade") or "")[:10],(x.get("nm_remark") or "")[:16]) for x in g])
