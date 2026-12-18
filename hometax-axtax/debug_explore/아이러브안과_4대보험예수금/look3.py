import json, sys, collections
sys.stdout.reconfigure(encoding="utf-8")
R = json.load(open("일반전표_2026.json", encoding="utf-8"))
amt = lambda r: int(r.get("mn_bungae1") or r.get("mn_bungae2") or 0)
dr = lambda r: str(r["ty_gubn"]) in ("1","3")
bal = collections.defaultdict(int)
for r in R:
    if r["cd_acctit"] == "25400": bal[r.get("nm_trade")] += (-amt(r) if dr(r) else amt(r))
print("예수금 대변잔액(거래처):", {k: len(str(abs(v)))*('-' if v<0 else '+') for k,v in bal.items()})
for r in R:
    if r["cd_acctit"] in ("82100","93000") and r.get("nm_trade") in ("근로복지공단","고용보험"):
        print(r["da_date"], r["no_acct"], r["nm_acctit"], r.get("nm_remark"), "차" if dr(r) else "대")
kw=("연금","건강","고용","4대","사회보험","회사부담","요양")
print(collections.Counter((r["cd_acctit"],r["nm_acctit"],r.get("nm_remark")) for r in R if r["cd_acctit"]!="25400" and any(w in str(r.get("nm_remark") or "") for w in kw)))
