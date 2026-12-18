import json, sys, collections
sys.stdout.reconfigure(encoding="utf-8")
R = json.load(open("일반전표_2026.json", encoding="utf-8"))
amt = lambda r: int(r.get("mn_bungae1") or r.get("mn_bungae2") or 0)
dr = lambda r: str(r["ty_gubn"]) in ("1","3")
# 예수금 대변 (급여 등) 거래처별 월별
c = collections.defaultdict(int); rem=collections.Counter()
for r in R:
    if r["cd_acctit"] == "25400" and not dr(r):
        c[(str(r["da_date"])[:6], r.get("nm_trade"))] += amt(r); rem[(r.get("nm_trade"), r.get("nm_remark"))]+=1
for k in sorted(c): 
    if k[1] in ("건강보험","국민연금","고용보험","근로복지공단"): print("대", k, c[k])
print(rem.most_common(15))
# 건강/연금/고용 거래처가 걸린 비용 계정
e = collections.Counter((r["cd_acctit"], r["nm_acctit"], r.get("nm_trade"), "차" if dr(r) else "대") for r in R if r.get("nm_trade") in ("건강보험","국민연금","고용보험","근로복지공단") and r["cd_acctit"]!="25400")
print(e)
