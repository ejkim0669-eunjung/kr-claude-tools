# 분개 전체 점검(읽기만): 수정 전 원장(원장대조_YYYY) 구분 기대값 ↔ 2026 원장(원장_점검_2026.json) — 2026-12-10
import json, re, sys
sys.stdout.reconfigure(encoding="utf-8")
CUT = "20260206"
def classify(dt, rm):
    if dt > CUT:
        return "이자비용" if rm.startswith("대출") else ("전력비" if "전기요금" in rm else ("건물-잔금" if "공사대금" in rm else "?"))
    if "경계복원" in rm and dt.startswith("2024"): return "토지"
    if re.search(r"^녹촌리 254-1$|녹촌리 255 외|소유권이전|부동산거래|재평가|감정평가|토목설계용역비|점용허가설계용역비", rm): return "토지"
    return "건물"
exp = {}; src = []
for y in (2024, 2025, 2026):
    for l in open(f"원장대조_{y}.txt", encoding="utf-8"):
        if l.startswith(("합", "전기이월")): continue
        h, tr, rm, gd = l.rstrip("\n").split(" | "); dt, no, kind, ch, da = h.split()
        v = int(ch[1:]) - int(da[1:]); c = classify(dt, rm); exp[c] = exp.get(c, 0) + v; src.append((dt, no, c, v))
L = json.load(open("원장_점검_2026.json", encoding="utf-8"))
n = lambda v: int(float(v or 0))
def lines(code): return [r for r in L[code] if r.get("da_date")]
def amt(r): return n(r.get("mn_bungae_cha")) - n(r.get("mn_bungae_dae"))
ok = True
def chk(name, cond):
    global ok; ok &= cond; print(("통과 " if cond else "★다름 ") + name)
s8 = lambda code: [amt(r) for r in lines(code) if r["da_date"] == "02-06" and str(r["no_acct"]).lstrip("0") == "8"]
chk("전표8 토지 = 기대 토지", s8("201") == [exp["토지"]])
chk("전표8 건물 = 기대 건물", s8("202") == [exp["건물"]])
chk("전표8 건설중인자산 대변 = 토지+건물", s8("214") == [-(exp["토지"] + exp["건물"])])
bal214 = sum(amt(r) for r in L["214"] if r.get("da_date") or "이월" in str(r.get("nm_remark")))
chk("건설중인자산 2026 기말 잔액 0", bal214 == 0)
chk("2/6 뒤 건설중인자산 줄 없음", not [r for r in lines("214") if r["da_date"].replace("-", "") > "0206"])
chk("토지 원장 줄 = 전표8 한 줄뿐(이월 없음)", len(lines("201")) == 1 and not [r for r in L["201"] if "이월" in str(r.get("nm_remark")) and amt(r)])
post = [x for x in src if x[2] == "이자비용"]
got = sorted((r["da_date"], amt(r)) for r in lines("931") if "대출" in str(r.get("nm_remark")) and r["da_date"].replace("-", "") > "0206")
want = sorted((f"{x[0][4:6]}-{x[0][6:]}", x[3]) for x in post)
chk(f"이자비용: 사용승인 뒤 대출이자 {len(want)}줄 날짜·금액", [g for g in got if g in want] == want)
pre_int = [r for r in lines("931") if "대출" in str(r.get("nm_remark")) and r["da_date"].replace("-", "") <= "0206"]
chk("이자비용에 사용승인 전 대출이자 없음", not pre_int)
el = [x for x in src if x[2] == "전력비"]
chk("전력비: 2/24·5/24 전기요금 줄 있음", all(any(r["da_date"] == f"{x[0][4:6]}-{x[0][6:]}" and str(r["no_acct"]) == x[1].zfill(5) for r in lines("816")) for x in el))
j = [x for x in src if x[2] == "건물-잔금"][0]
chk("건물: 7/20 공사대금 금액", any(r["da_date"] == "07-20" and amt(r) == j[3] for r in lines("202")))
print("결과:", "전부 통과" if ok else "다른 곳 있음")
json.dump({k: v for k, v in exp.items()}, open("점검_기대값.json", "w", encoding="utf-8"))
