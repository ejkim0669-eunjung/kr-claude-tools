# 미지급금(25300) 대변 거래처 빈 '사업소득 등 지급' 줄 → 그날 사업소득자료(SWBU0102) 사람별 차인지급액 합이 같을 때만 사람별로 나눌 계획. 읽기만.
import json, re, collections, unicodedata, sys
sys.stdout.reconfigure(encoding="utf-8")
d = r"C:\hometax-axtax\debug_explore\에이블투앤티포_통장확인\\"
G = [r for r in json.load(open(d + "일반전표_20261210.json", encoding="utf-8")) if r.get("da_date")]
amt = lambda r: int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0)
k = lambda s: re.sub(r"\s", "", unicodedata.normalize("NFKC", str(s or ""))).upper()
code = collections.defaultdict(set)
for r in G:
    c = str(r.get("cd_trade") or "").strip()
    if c: code[k(r.get("nm_trade"))].add(c)
W = collections.defaultdict(list)
for m in range(1, 13):
    for p in json.load(open(d + f"SWBU0102_{m:02d}_상세.json", encoding="utf-8")):
        for x in p["det"] or []:
            W[x["ym_pay"] + x["dd_pay"]].append((k(p["name"]), round(x["am_pay"]) - round(x["am_income"] or 0) - round(x["am_inhabit"] or 0)))
plans, skip = [], []
for r in G:
    if r["cd_acctit"] != "25300" or str(r["ty_gubn"]) != "4" or str(r.get("cd_trade") or "").strip() or "사업소득" not in str(r.get("nm_remark")): continue
    day = str(r["da_date"]); ps = W.get(day, [])
    if not ps or sum(v for _, v in ps) != amt(r): skip.append((day, str(r["no_acct"]), "자료 합 다름")); continue
    agg = collections.defaultdict(int)
    for n, v in ps: agg[n] += v      # 같은 사람 두 건은 한 줄로
    for n in list(agg):   # 영문 이름은 괄호 안 글자로 거래처 찾기: 반(PHAMVANHOANG) → 팜반황(PHAM VAN HOANG)
        if len(code.get(n, set())) != 1 and "(" in n:
            e = n.split("(")[1].rstrip(")")
            hit = {c for nm, cs in code.items() if "(" in nm and nm.split("(")[1].rstrip(")") == e for c in cs}
            if len(hit) == 1: code[n] = hit
    miss = [n for n in agg if len(code.get(n, set())) != 1]
    if miss: skip.append((day, str(r["no_acct"]), f"코드 없음/여럿 {miss}")); continue
    plans.append(dict(da_date=r["da_date"], no_acct=str(r["no_acct"]), remark=r.get("nm_remark"), amt=amt(r),
                      people=[(n, next(iter(code[n])), v) for n, v in agg.items()]))
json.dump(plans, open(d + "대변나누기_계획.json", "w", encoding="utf-8"), ensure_ascii=False)
print("나눌 전표", len(plans), "사람 줄", sum(len(p["people"]) for p in plans))
for p in plans: print(" ", p["da_date"], p["no_acct"], len(p["people"]), "명")
for s in skip: print("  건너뜀", *s)
r = [g for g in G if g["cd_acctit"] == "25300" and str(g["ty_gubn"]) == "4"][0]
print("대변 금액 칸:", {c: r.get(c) is not None and r.get(c) != 0 for c in ("mn_bungae1", "mn_bungae2")})
