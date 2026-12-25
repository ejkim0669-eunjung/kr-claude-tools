# 읽기만: 카드 매입 '중복전표'(4) 줄이 매입매출전표·일반전표에 이미 있는지 → 중복대조_N.json.  python -I -u dup_check.py 29
import sys,os,re,json,collections
H=os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0,r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_card_sales_axtax as M, wehago_research_salary_axtax as W
A,S=M.A,M.S; S.YEAR=2026; sys.stdout.reconfigure(encoding="utf-8"); I=int(sys.argv[1]); cl=lambda s:re.sub(r"\s","",s or "")
R=next(iter(json.load(open(f"{H}/줄_{I}.json",encoding="utf-8"))["items"].values()))
dup=[r for r in R if r["ty_jungstat"]=="4"]; ms=sorted({int(str(r["da_sbook"])[4:6]) for r in dup})
with sync_playwright() as p:
    ctx=p.chromium.connect_over_cdp(A.CDP).contexts[0]; [main]=[x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]
    [(idx,kind,name,biz)]=A.load_targets({I}); src=open(H+"/scan.py",encoding="utf-8").read(); ns={"A":A}; exec(src[src.index("def names_of"):src.index("def wait_quiet")],ns)
    sa=A.open_smarta(ctx,main,biz,name,idx)
    try:
        ns["same_firm"](sa,ns["names_of"](main,biz)); M.open_sabk(sa); sab=[r for m in ms for r in M.sabk_month(sa,m)[0]]
        sa.evaluate("()=>{location.hash=location.hash.replace('SABK0103','SABK0102')}"); sa.wait_for_timeout(7000); gen=W.show_period(sa,f"{ms[0]:02d}01","1130")
    finally: sa.close()
sent=collections.Counter((str(r["da_sbook"]),int(r["mn_total"])) for r in R if r["ty_jungstat"]=="2")
s=collections.defaultdict(list); [s[str(r["da_date"]),int(r["mn_sum"])].append(r) for r in sab]
g=collections.defaultdict(list); [g[str(r["da_date"]),int(float(r.get("mn_bungae1") or 0)+float(r.get("mn_bungae2") or 0))].append(r) for r in gen]
c=collections.Counter(); out=[]
for r in dup:
    k=(str(r["da_sbook"]),int(r["mn_total"])); a=[x for x in s[k] if cl(x["nm_trade"])==cl(r["nm_trade"])]; w=("매입매출전표에 같은 날·금액·상호 있음" if a else "매입매출전표에 같은 날·금액만 있음" if s[k] else "일반전표에 같은 날·금액 있음" if g[k] else "전표에 없음")
    extra=len(s[k])-sent[k]; c[w+(" / 카드 확정줄 뺀 여유 "+str(extra))]+=1; out.append({"key":f"{r['da_sbook']}-{r['sq_sbook']}","결과":w,"유형":[x["ty_mth2"] for x in s[k]],"손댐":[bool(x.get("dt_modify")) for x in s[k]],"여유":extra})
json.dump(out,open(f"{H}/중복대조_{I}.json","w",encoding="utf-8"),ensure_ascii=False,indent=1); print(len(dup),len(sab),len(gen),*c.items(),sep="\n")
