# -*- coding: utf-8 -*-
"""sabk0113.json(분개장) 요약: 계정 목록 + '연구'·급여 관련 전표 줄 (금액은 자릿수만)."""
import sys, os, json, collections
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
j = json.load(open(os.path.join(HERE, "sabk0113.json"), encoding="utf-8"))[0]["json"]
rows = j.get("resultData", j)
if isinstance(rows, dict):
    print("키:", list(rows)); rows = next(v for v in rows.values() if isinstance(v, list))
print("줄", len(rows))
print("연구 들어간 계정:", sorted({(r["cd_acctit"], r["nm_acctit"]) for r in rows if "연구" in (r.get("nm_acctit") or "")}))
hit = {(r["da_date"], r["no_acct"]) for r in rows
       if "연구" in (r.get("nm_acctit") or "") + (r.get("nm_remark") or "") + (r.get("nm_bjoh") or "")}
v = collections.defaultdict(list)
for r in rows:
    if (r["da_date"], r["no_acct"]) in hit:
        v[(r["da_date"], r["no_acct"])].append(r)
for k in sorted(v):
    print(k)
    for r in v[k]:
        a = int(r.get("mn_bungae1") or 0) or int(r.get("mn_bungae2") or 0)
        print("   ", r.get("nm_gubun_bungae"), r["cd_acctit"], r["nm_acctit"], "|", r.get("nm_trade") or "", "|", r.get("nm_remark") or "", "|", r.get("nm_emp") or "", "| 금액", len(str(a)), "자리")
