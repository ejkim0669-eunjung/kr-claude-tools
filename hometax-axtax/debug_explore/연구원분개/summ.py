# -*- coding: utf-8 -*-
"""swsa0106_근로.json 요약: 줄마다 분개 계정별 줄 수·금액 자릿수 (금액은 채팅에 안 냄)."""
import sys, os, json, collections
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
d = json.load(open(os.path.join(HERE, "swsa0106_근로.json"), encoding="utf-8"))
for r, x in zip(d["rows"], d["det"]):
    g = collections.Counter()
    s = collections.defaultdict(int)
    for y in x.get("grp4") or []:
        k = (y["fg_name"], y["cd_acctit"], y["nm_acctit"], y.get("nm_rmk"))
        g[k] += 1; s[k] += int(y.get("am_cha") or 0) + int(y.get("am_dae") or 0)
    print(r["ym_rvrs"], r["dt_pay"], r.get("fg_name"), "전표", r.get("dt_isu") or "-", "| grp2", len(x.get("grp2") or []), "grp3", len(x.get("grp3") or []))
    for k, n in g.items():
        print("   ", k, f"{n}줄", f"금액 {len(str(s[k]))}자리")
print("grp2 항목:", sorted({y.get("nm_isucha") for x in d["det"] for y in x.get("grp2") or []}))
print("grp4 칸:", sorted({k for x in d["det"] for y in x.get("grp4") or [] for k in y}))
