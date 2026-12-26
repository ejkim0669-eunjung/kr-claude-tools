# 읽기만: 새로 읽은 재검\줄_N ↔ 처음 읽은 줄_N. 고친 줄은 기대대로, 나머지는 그대로인지
import json,glob,re,os,collections,sys
sys.stdout.reconfigure(encoding="utf-8"); H=os.path.dirname(os.path.dirname(os.path.abspath(__file__))); J=lambda p:json.load(open(p,encoding="utf-8"))
prot=set(J(H+"/신고회사.json")); fixed={}
for f in glob.glob(r"C:\hometax-axtax\백업\카드매입재전송_20261225\*_수정전.json"):
    i=int(re.match(r"\d+",os.path.basename(f))[0])
    if os.path.exists(f.replace("수정전.json","삭제줄.json.done")):
        for t in J(f)["todo"]: fixed[i,t["key"]]=t
k=lambda r:f"{r['da_sbook']}-{r['sq_sbook']}"; ok=bad=0; seen=set()
for f in sorted(glob.glob(H+"/재검/줄_*.json"),key=lambda x:int(re.search(r"_(\d+)",x)[1])):
    i=int(re.search(r"_(\d+)",f)[1]); a={k(r):r for r in next(iter(J(H+f"/줄_{i}.json")["items"].values()),[])} if os.path.exists(H+f"/줄_{i}.json") else {}
    b={k(r):r for r in next(iter(J(f)["items"].values()),[])}; ch=collections.Counter(); g=x=0
    for q,r in b.items():
        t=fixed.get((i,q)); s=(r["ty_jungstat"],r["ty_mth2"],r["cd_acctit_cha"],int(r["mn_total"]))
        if t:
            seen.add((i,q)); good=s==("2",t.get("to","3"),t["acct"] or t["cha"],t["total"]); g+=good; x+=not good
            if not good: print("   ★다름",i,q,r["nm_trade"],s[:3],"기대",t.get("to","3"),t["acct"] or t["cha"])
        elif q in a:
            o=a[q]; so=(o["ty_jungstat"],o["ty_mth2"],o["cd_acctit_cha"],int(o["mn_total"]))
            if so!=s: ch[("신고기간 " if i in prot and q<"20261001" else "")+f"{so[:3]}→{s[:3]}"]+=1
        else: ch["새 줄 "+q[:6]+"/"+r["ty_jungstat"]]+=1
    gone=len(set(a)-set(b)); ok+=g; bad+=x
    print(i,"줄",len(b),"고친줄 맞음",g,"다름",x,"| 그 밖 바뀜",dict(ch),"| 없어짐",gone)
print("합 맞음",ok,"다름",bad,"못 본 고친 줄",len(set(fixed)-seen))
