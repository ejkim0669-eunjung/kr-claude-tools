"""전송 뒤: 새 원장(ledger.json) 12/24 매출 차변 ↔ plan.json (거래처·계정·부서·금액)."""
import json, collections, plan as X, sys
C = collections.Counter
S = {f"{r['da_sbook']}-{r['sq_sbook']}": r for r in X.S}
P = X.J("plan.json")
want = C((p["t"], *p["o11"][0], int(float(S[p["key"]]["mn_total"]))) for p in P)
got = C((r["cd_trade"], r["code"], r["dep"], int(float(r["mn_bungae_cha"]))) for r in X.led if str(r["da_date_all"]) == "20261224")
print("계획", sum(want.values()), "원장", sum(got.values()), "계획에만", sum((want - got).values()), "원장에만", sum((got - want).values()))
print(C(k[1:3] for k in got.elements()))
