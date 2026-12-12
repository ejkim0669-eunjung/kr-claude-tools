# 한신소망사랑 공매 토지 분개 검토(읽기만): 토지·건설중인자산 줄 ↔ PDF 서류, 관련 계정 거래처별 잔액 — 2026-12-10
import json, os, sys
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
GL = json.load(open(os.path.join(HERE, "일반전표_2026.json"), encoding="utf-8"))
def walk(x):
    if isinstance(x, dict):
        if "cd_acctit" in x: yield x
        for v in x.values(): yield from walk(v)
    elif isinstance(x, list):
        for v in x: yield from walk(v)
SB = []   # 매입매출 분개 줄(측량·수임료)
for f in ("우신_매입매출.json", "통일_매입매출.json"):
    for o in json.load(open(os.path.join(HERE, f), encoding="utf-8")):
        if o["row"].get("nm_good") in ("아동동 71-3 측량설계비", "수임료"):
            for x in walk(o["bungae"]):
                SB.append(dict(x, src="매입매출", da=str(o["row"]["da_date"]), ty=o["row"]["ty_mth2"], good=o["row"]["nm_good"]))
amt = lambda r: (int(float(r.get("mn_bungae1") or 0)), int(float(r.get("mn_bungae2") or 0)))
L = []
for r in [g for g in GL if g.get("cd_acctit")]:
    a, b = amt(r); L.append(dict(src="일반", da=f"2026{int(r['month']):02d}{int(r['day']):02d}", no=r["no_acct"], ac=str(r["cd_acctit"]), nm=r["nm_acctit"], cha=a, dae=b, tr=r.get("nm_trade") or "", rem=r.get("nm_remark") or ""))
for r in SB:
    a, b = amt(r); L.append(dict(src="매입매출", da=r["da"], no=r.get("no_acct"), ac=str(r["cd_acctit"]), nm=r["nm_acctit"], cha=a, dae=b, tr=r.get("nm_trade") or "", rem=r.get("nm_remark") or "", ty=r["ty"]))
out = []
land = [x for x in L if x["ac"] == "20100"]
out.append("■ 토지(20100) 줄"); tot = 0
for x in land:
    tot += x["cha"] - x["dae"]; out.append(f"{x['src']} {x['da']} {x['no']} 차 {x['cha']:,} 대 {x['dae']:,} | {x['tr']} | {x['rem']}")
out.append(f"토지 합계 {tot:,}")
# PDF 서류 + 사람이 정한 것
DOC = {"보증금": 21415700, "잔대금": 198584300, "취득세": 26400000, "지방교육세·농특세": 879990 + 945240, "말소 등록면허세·지방교육세": 72000,
       "국민주택채권 매도손실": 1855038, "등기신청수수료": 76000}
docsum = sum(DOC.values())
sv = [x for x in L if x["src"] == "매입매출" and x["ac"] == "20100" and "측량" in x["rem"] + x["tr"] or (x["src"] == "매입매출" and x["ac"] == "20100")]
out.append(f"PDF 서류 합 {docsum:,}")
extra = tot - docsum
out.append(f"토지 합 − 서류 합 = {extra:,} (서류 없는 것: 법무비용·측량비·철거 소송비·수임료 대체 등)")
# 관련 계정 거래처별 잔액
out.append(""); out.append("■ 관련 계정 거래처별 잔액(차−대), 2026 일반전표+위 매입매출 두 건")
for ac in ("21400", "13100", "25300", "13400"):
    bal = {}
    for x in L:
        if x["ac"] == ac and (ac != "25300" or any(k in x["tr"] for k in ("통일", "우신"))) and (ac != "13100" or "통일" in x["tr"]):
            bal[x["tr"]] = bal.get(x["tr"], 0) + x["cha"] - x["dae"]
    out.append(f"{ac}: " + ", ".join(f"{k}={v:,}" for k, v in bal.items()))
# 부가세: 측량(54) 수임료(51)
out.append(""); out.append("■ 매입매출 두 건 분개")
for x in L:
    if x["src"] == "매입매출": out.append(f"{x['da']} 유형{x['ty']} {x['ac']} {x['nm']} 차 {x['cha']:,} 대 {x['dae']:,} | {x['rem']}")
p = os.path.join(HERE, "검토_20261210.txt"); open(p, "w", encoding="utf-8").write("\n".join(out))
# 화면엔 자릿수만
for l in out:
    import re
    print(re.sub(r"\d[\d,]{3,}", lambda m: f"[{len(m.group().replace(',', ''))}자리]", l))
# 서류 없는 토지 줄 = 법무비용 + 철거 소송비 + 수임료 대체 + 측량비 인지 확인
nodoc = sum(x["cha"] for x in land if x["rem"] in ("법무비용", "철거 소송비용", "수임료 토지 대체") or "측량" in x["rem"])
print("서류 없는 4줄 합 = 차이?", nodoc == extra)
