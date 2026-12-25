import sys,json,collections
sys.path.insert(0,r"C:\hometax-axtax")
import wehago_trade_code_inv_axtax as V, wehago_book_check_axtax as B, wehago_trade_code_axtax as T
P=("108","120","251","253"); rows=B.parse_rows(sys.argv[1]); lim=int(sys.argv[2])
for no,sfx,name,biz,f in B.entries(B.load_targets(rows)):
    if not f: continue
    d=json.load(open(f,encoding="utf-8")); 
    if d["gisu"][1]<"20260101": continue
    by=collections.defaultdict(list)
    for r in d["gl"]: by[r["da_date"],r["no_acct"]].append(r)
    print("#####",no,sfx,name)
    n=0
    for r in d["gl"]:
        if str(r["da_date"])>="20261001" and str(r.get("cd_acctit"))[:3] in P and T.blank(r):
            n+=1
            if n>lim: break
            o=[x for x in by[r["da_date"],r["no_acct"]] if x is not r]
            print(r["da_date"],r["no_acct"],r["nm_acctit"],r["ty_gubn"],r["nm_remark"],T.amt(r),"||"," / ".join(f"{x['nm_acctit']}{x['ty_gubn']}[{(x['nm_trade'] or '').strip()}]{x['nm_remark']} {T.amt(x)}" for x in o[:4]),len(o))
