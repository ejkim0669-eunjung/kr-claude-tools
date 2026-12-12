# -*- coding: utf-8 -*-
"""외상매출금 거래처 빈 줄 ↔ 매입매출장 매출(합계금액) 금액 대조. 먼저 거래처 있는 줄로 같은 방법이 맞는지 시험."""
import json, collections
S = json.load(open("sales.json", encoding="utf-8"))["rows"]
print("ty_mth", collections.Counter((r.get("ty_mth"), r.get("nm_mth2")) for r in S if r.get("ty_col") is None).most_common(12))
sales = [r for r in S if r.get("ty_col") is None and str(r.get("ty_mth")) == "1"]
by = collections.defaultdict(list)
for r in sales:
    by[int(r.get("mn_sum") or 0)].append(r)
G = []
for f in ["rows_0101.json", "rows_1001.json", "rows_1101.json", "rows_1201.json"]:
    G += [r for r in json.load(open(f, encoding="utf-8")) if str(r.get("cd_acctit", "")).startswith("108")]
amt = lambda r: int(r.get("mn_bungae2") or 0) or int(r.get("mn_bungae1") or 0)
def cand(r):   # 그 날 이전 매출 중 같은 합계금액 → 거래처 코드들
    return {(s.get("cd_trade"), s.get("nm_trade")) for s in by.get(amt(r), []) if str(s.get("da_date")) <= str(r["da_date"])}
test = collections.Counter()
for r in G:
    if (r.get("cd_trade") or "").strip() and str(r.get("ty_gubn")) == "4":
        c = cand(r)
        test["후보0" if not c else "후보여럿" if len(c) > 1 else "같음" if int(list(c)[0][0] or -1) == int(r["cd_trade"]) else "다름"] += 1
print("시험(거래처 있는 대변 줄):", dict(test))
out = []
for r in G:
    if not (r.get("cd_trade") or "").strip():
        c = cand(r)
        out.append({"date": r["da_date"], "no": r["no_acct"], "gubn": r.get("ty_gubn"), "remark": r.get("nm_remark"), "자리": len(str(amt(r))),
                    "상태": "하나" if len(c) == 1 else "없음" if not c else "여럿", "후보": sorted(c, key=str)})
json.dump(out, open("amtmatch.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("빈 줄", len(out), collections.Counter(o["상태"] for o in out))
for o in out: print(o["date"], o["no"], o["gubn"], o["remark"], o["상태"], o["후보"][:3])
