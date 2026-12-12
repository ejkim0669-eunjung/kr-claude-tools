# -*- coding: utf-8 -*-
"""10월: 회계전표처리 원래 분개(grp2 항목·grp4) vs 분개장 실제 전표 줄 비교. 금액은 같음/다름·차이 자릿수만."""
import sys, os, json
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
gl = json.load(open(os.path.join(HERE, "sabk0113.json"), encoding="utf-8"))[0]["json"]; gl = gl.get("resultData", gl)["data"]
sw = json.load(open(os.path.join(HERE, "swsa0106_근로.json"), encoding="utf-8"))
pay = json.load(open(os.path.join(HERE, "급여_10_11.json"), encoding="utf-8"))
amt = lambda r: int(r.get("mn_bungae1") or 0) or int(r.get("mn_bungae2") or 0)
for m, dt in (("10", "20261023"), ("11", "20261125")):
    i = [k for k, r in enumerate(sw["rows"]) if r["dt_pay"] == dt][0]
    d = sw["det"][i]
    print(f"== {m}월 회계전표처리 grp2(지급항목):")
    g2 = [(x.get("nm_isucha"), int(x.get("am_cha") or x.get("mn_cha") or 0) if False else x) for x in d["grp2"]]
    print("   칸:", sorted(d["grp2"][0]))
    sw_cha = [int(x.get("am_cha") or 0) for x in d["grp4"] if x["fg_name"] == "차변"]
    gl_rows = [r for r in gl if r["da_date"] == dt and r.get("nm_remark", "").startswith("급여") and r["nm_gubun_bungae"] == "차변"]
    gl_cha = [(r["cd_acctit"], amt(r)) for r in gl_rows]
    print("   회계전표처리 차변 줄", len(sw_cha), "/ 분개장 차변 줄", len(gl_cha))
    for k, (cd, a) in enumerate(gl_cha):
        same = [j for j, b in enumerate(sw_cha) if b == a]
        print(f"   분개장 {k} {cd}: 회계전표처리 같은 금액 줄 {same}")
    for j, x in enumerate(d["grp2"]):
        name = x.get("nm_isucha")
        per = {p: v.get(name, 0) for p, v in pay[m].items()}
        print(f"   grp2 {j} {name} {x.get('cd_acctit')} | 김동민 몫 있음: {bool(per.get('김동민'))}")
