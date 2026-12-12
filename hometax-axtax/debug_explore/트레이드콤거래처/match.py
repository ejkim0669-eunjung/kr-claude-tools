# -*- coding: utf-8 -*-
import json, collections, re, sys
MD = sys.argv[1] if len(sys.argv) > 1 else "1001"
key = lambda s: re.sub(r"\s", "", str(s or "")).upper()
past = json.load(open("rows_0101.json", encoding="utf-8"))
oct_ = json.load(open(f"rows_{MD}.json", encoding="utf-8"))
ar = lambda rs: [r for r in rs if str(r.get("cd_acctit", "")).startswith("108")]
hist = collections.defaultdict(collections.Counter)
for r in ar(past):
    if (r.get("cd_trade") or "").strip():
        hist[key(r.get("nm_remark"))][(r["cd_trade"], r.get("nm_trade"))] += 1
plan = []
for i, r in enumerate(oct_):
    if str(r.get("cd_acctit", "")).startswith("108") and not (r.get("cd_trade") or "").strip():
        h = hist.get(key(r.get("nm_remark")), {})
        st = "넣기" if len(h) == 1 else ("후보없음" if not h else "후보여럿")
        plan.append({"i": i, "date": r["da_date"], "no": r["no_acct"], "remark": r.get("nm_remark"), "old": r.get("cd_trade") or "", "상태": st, "후보": [list(k) + [v] for k, v in h.items()]})
json.dump(plan, open(f"plan_{MD}.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(collections.Counter(p["상태"] for p in plan))
for p in plan: print(p["i"], p["date"], p["no"], p["remark"], p["상태"], p["후보"])
