import sys,json,collections,glob,os
sys.path.insert(0,r"C:\hometax-axtax")
import wehago_trade_code_inv_axtax as V, wehago_book_check_axtax as B, wehago_trade_code_axtax as T
P=("108","120","251","253")
tot=collections.Counter()
for no,sfx,name,biz,f in B.entries(B.load_targets(None)):
    if not f or any(x in name for x in B.EXCLUDE+B.DUP_ONLY): continue
    d=json.load(open(f,encoding="utf-8"))
    if d["gisu"][1]<"20260101": continue
    L=[r for r in d["gl"] if str(r.get("cd_acctit"))[:3] in P and T.blank(r)]
    g=V.judge(d["gl"],d["sales"])
    c=collections.Counter(o["상태"] for o in g if o["acct"][:3] in P)
    a=collections.Counter(str(r["cd_acctit"])[:3] for r in L)
    tot+=c
    if L: print(no,sfx,"법인" if B.corp(biz) else "개인",d["gisu"][0],dict(a),dict(c))
print(tot)
