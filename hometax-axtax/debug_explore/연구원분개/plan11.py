# -*- coding: utf-8 -*-
"""11월 분개안 — 급여대장만 기준 (회계전표처리 금액은 안 씀, 사용자 2026-12-07).
전월(1~9월) 꼴 증명: 80900 = 김동민 지급액계, 80200 = 지급액계 총합 − 김동민 지급액계.
금액 든 안은 분개안_11월.txt, 화면엔 검산 결과만."""
import sys, os, json
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
gl = json.load(open(os.path.join(HERE, "sabk0113.json"), encoding="utf-8"))[0]["json"]; gl = gl.get("resultData", gl)["data"]
pay = {**{int(k): v for k, v in json.load(open(os.path.join(HERE, "급여_1_9.json"), encoding="utf-8")).items()},
       **{int(k): v for k, v in json.load(open(os.path.join(HERE, "급여_10_11.json"), encoding="utf-8")).items()}}
amt = lambda r: int(r.get("mn_bungae1") or 0) or int(r.get("mn_bungae2") or 0)
DAYS = {1: "20260123", 2: "20260225", 3: "20260325", 4: "20260424", 5: "20260522", 6: "20260625",
        7: "20260724", 8: "20260825", 9: "20260923", 10: "20261023", 11: "20261125"}
for m in range(1, 11):
    v = [r for r in gl if r["da_date"] == DAYS[m] and r.get("nm_remark") == "급여등지급" and r["nm_gubun_bungae"] == "차변"]
    s802 = sum(amt(r) for r in v if r["cd_acctit"] == "80200")
    s809 = sum(amt(r) for r in v if r["cd_acctit"] == "80900")
    tot, kim = sum(p["지급액계"] for p in pay[m].values()), pay[m]["김동민"]["지급액계"]
    print(f"{m}월 80200 줄 {sum(r['cd_acctit'] == '80200' for r in v)} | 80900=김동민 지급액계 {s809 == kim} | 80200=총합−김동민 {s802 == tot - kim}")
p = pay[11]
tot, kim = sum(x["지급액계"] for x in p.values()), p["김동민"]["지급액계"]
v = [r for r in gl if r["da_date"] == DAYS[11] and r.get("nm_remark") == "급여등지급" and r["nm_gubun_bungae"] == "차변"]
assert sum(amt(r) for r in v) == tot, "11월 전표 차변 합 ≠ 급여대장 지급액계 총합 — 멈춤"
with open(os.path.join(HERE, "분개안_11월.txt"), "w", encoding="utf-8") as f:
    f.write("도화기술 2026-11-25 급여 전표 차변 (대변은 그대로) — 급여대장 기준, 1~9월과 같은 꼴\n")
    f.write(f"지금: 80200 직원급여 {len(v)}줄 합 {tot:,}\n")
    f.write(f"바꿀 것: 80200 직원급여 {tot - kim:,}\n          80900 연구원 급여 (거래처 김동민) {kim:,}\n차변 합 {tot:,} 변동 없음\n")
print(f"11월: 지금 80200 {len(v)}줄, 차변 합 = 급여대장 총합 확인 | 80900 {len(str(kim))}자리, 80200 {len(str(tot - kim))}자리")
