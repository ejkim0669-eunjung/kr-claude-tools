import sys,json,os,datetime
sys.path.insert(0,r"C:\hometax-axtax")
import wehago_trade_code_inv_axtax as V, wehago_book_check_axtax as B, wehago_trade_code_axtax as T
V.OUTDIR=r"C:\hometax-axtax\debug_explore\채권채무코드\전체빈줄"
P=("108","120","251","253"); k=lambda r:(str(r["da_date"]),r["no_acct"],r.get("sq_acttax2") or r.get("ln_acct") or r["nm_remark"],str(r["cd_acctit"])[:3],T.amt(r))
for no,sfx,name,biz,f in B.entries(B.load_targets(None)):
    g=os.path.join(V.OUTDIR,f"gl_{no:03d}{sfx}.json")
    if not f: continue
    old=json.load(open(f,encoding="utf-8"))["gl"]
    nd=[r for r in old if not r.get("da_date")]
    if no in (9,13,35,48,51,53): print(no,"옛 줄",len(old),"날짜없는 줄",len(nd))
    if not os.path.exists(g) or datetime.date.fromtimestamp(os.path.getmtime(g))!=B.TODAY: continue
    new=json.load(open(g,encoding="utf-8")); new=new["gl"] if isinstance(new,dict) else new
    sel=lambda L:{k(r):r for r in L if str(r.get("da_date") or "")>="20261001" and str(r.get("cd_acctit"))[:3] in P}
    a,b=sel(old),sel(new)
    ob={x for x in a if T.blank(a[x])}; nb={x for x in b if T.blank(b[x])}
    if ob or nb: print(no,sfx,"옛빈",len(ob),"새빈",len(nb),"| 채워짐",sum(x in b and not T.blank(b[x]) for x in ob),"사라짐",sum(x not in b for x in ob),"새로생김",len(nb-ob))
