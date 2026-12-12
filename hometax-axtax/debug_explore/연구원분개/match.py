# -*- coding: utf-8 -*-
"""10월 분개장 80900(연구원 급여) 금액이 김동민 10월 급여의 어떤 항목 합과 같은지 찾기 (금액은 안 찍음)."""
import sys, os, json, itertools
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
gl = json.load(open(os.path.join(HERE, "sabk0113.json"), encoding="utf-8"))[0]["json"]; gl = gl.get("resultData", gl)["data"]
pay = json.load(open(os.path.join(HERE, "급여_10_11.json"), encoding="utf-8"))
amt = lambda r: int(r.get("mn_bungae1") or 0) or int(r.get("mn_bungae2") or 0)
SUMS = {"지급액계", "공제액계", "차인지급액"}
for m, dt in (("10", "20261023"), ("11", "20261125")):
    v = [r for r in gl if r["da_date"] == dt and r.get("nm_remark", "").startswith("급여")]
    print(f"{m}월 전표 줄 {len(v)}:", [(r["nm_gubun_bungae"], r["cd_acctit"], r.get("nm_trade")) for r in v])
    who = {k: x for k, x in pay[m].items() if "김동민" in k}
    print(f"{m}월 김동민 행:", list(who), "| 사람:", list(pay[m]))
    print(f"{m}월 연구개발비 받는 사람:", [k for k, x in pay[m].items() if x.get("연구개발비")])
    tot = sum(x["지급액계"] for x in pay[m].values())
    cha = sum(amt(r) for r in v if r["nm_gubun_bungae"] == "차변" and r["cd_acctit"] in ("80200", "80900"))
    print(f"{m}월 급여 차변(802+809) 합 = 지급액계 총합?", cha == tot)
    r809 = [amt(r) for r in v if r["cd_acctit"] == "80900"]
    if r809 and who:
        x = list(who.values())[0]
        items = [k for k, a in x.items() if not k.startswith("_") and k not in SUMS and a]
        print("  김동민 0 아닌 항목:", items)
        print("  809 = 김동민 지급액계?", r809[0] == x["지급액계"])
        for n in range(1, len(items) + 1):
            for comb in itertools.combinations(items, n):
                if sum(x[k] for k in comb) == r809[0]:
                    print("  809 = 합", comb)

