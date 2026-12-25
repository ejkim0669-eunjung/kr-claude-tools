"""12월 확정가능 줄마다 부서·차변계정 = 같은 거래처 '기장료' 매출의 가장 최근 달(10·11월) 원장 줄. 결과 plan.json."""
import json,collections,re,sys
sys.stdout.reconfigure(encoding="utf-8")
H=r"C:\hometax-axtax\debug_explore\역삼매출부서"+"\\"
C=collections.Counter; J=lambda f:json.load(open(H+f,encoding="utf-8"))
S=J("saac0103.json"); L=J("ledger.json")
led=[r|{"code":k,"dep":(r.get("cd_dept") or "").strip().zfill(8) if (r.get("cd_dept") or "").strip() else "", "cd_trade":str(r.get("cd_trade") or "").strip().zfill(10)} for k,R in L.items() for r in R if r.get("da_date_all") and int(float(r.get("mn_bungae_cha") or 0)) and str(r.get("ty_mth2") or "") not in ("","0")]
if __name__=="__main__": print("ty_mth2",C(r["ty_mth2"] for r in led)); print(C((str(r["da_date_all"])[:6],r["code"],r["dep"],r["nm_dept"]) for r in led if str(r["da_date_all"])>="202610"))
gi=lambda s:"기장" in (s or "")
plan=[]; 
for r in S:
    if r["ty_jungstat"]!="1" or "플레이모도" in r["nm_trade"]: continue   # 제외 거래처(2026-12-24 만 사용자 말로 포함)
    X=sorted((str(h["da_date_all"]),h["nm_remark"],h["code"],h["dep"],int(float(h["mn_bungae_cha"]))==int(float(r["mn_total"]))) for h in led if h["cd_trade"]==r["cd_trade"])
    G=[h for h in X if gi(h[1])] or X; O={m:{h[2:4] for h in G if h[0][:6]==m} for m in ("202610","202611")}
    plan.append({"key":f"{r['da_sbook']}-{r['sq_sbook']}","t":r["cd_trade"],"nm":r["nm_trade"],"cha":r["cd_acctit_cha"],"good":r["nm_good"],"o10":sorted(O["202610"]),"o11":sorted(O["202611"]),"hist":X})
if __name__=="__main__":
    print("12월 거래처 중복",[k for k,n in C(p["t"] for p in plan).items() if n>1])
    k=C()
    for p in plan:
        a,b=p["o10"],p["o11"]; s="같음" if a==b and len(a)==1 else "10월만" if len(a)==1 and not b else "11월만" if len(b)==1 and not a else "없음" if not a and not b else "다름"
        k[s,str(b or a)]+=1
        if s!="같음": print(s,p["t"],p["nm"],p["hist"])
    for x in sorted(k.items(),key=str): print(x)
    json.dump(plan,open(H+"plan.json","w",encoding="utf-8"),ensure_ascii=False)
