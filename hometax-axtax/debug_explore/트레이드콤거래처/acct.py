# -*- coding: utf-8 -*-
"""계정 앞자리(251 외상매입금 / 253 미지급금 / 108 외상매출금)의 거래처 빈 줄(공백만 포함) →
 ① 1~9월 같은 적요(공백무시·대문자)의 거래처가 하나면 '넣기'
 ② 아니면 매입매출장(매출 108 → ty_mth 1, 그 밖 → 2) 합계금액이 같은 그날 이전 거래처 후보(참고, 시험 정확도 같이 출력)
사용: python -I acct.py 251   → plan_251.json"""
import json, collections, re, sys
P = sys.argv[1]
key = lambda s: re.sub(r"\s", "", str(s or "")).upper()
has = lambda r: bool((r.get("cd_trade") or "").strip())
mth = "1" if P == "108" else "2"
G = []
for f in ["rows_0101.json", "rows_1001.json", "rows_1101.json", "rows_1201.json"]:
    G += [r for r in json.load(open(f, encoding="utf-8")) if str(r.get("cd_acctit", "")).startswith(P)]
hist = collections.defaultdict(set)
for r in G:
    if has(r) and str(r["da_date"]) < "20261001":
        hist[key(r.get("nm_remark"))].add((r["cd_trade"], r.get("nm_trade")))
S = [r for r in json.load(open("sales.json", encoding="utf-8"))["rows"] if r.get("ty_col") is None and str(r.get("ty_mth")) == mth]
by = collections.defaultdict(list)
for s in S:
    by[int(s.get("mn_sum") or 0)].append(s)
amt = lambda r: int(r.get("mn_bungae2") or 0) or int(r.get("mn_bungae1") or 0)
cand = lambda r: {(f"{int(s['cd_trade']):010d}" if str(s.get('cd_trade') or '').strip().isdigit() else s.get('cd_trade'), s.get("nm_trade"))
                  for s in by.get(amt(r), []) if str(s.get("da_date")) <= str(r["da_date"])}
test = collections.Counter()
for r in G:
    if has(r):
        c = cand(r)
        test["후보0" if not c else "후보여럿" if len(c) > 1 else "같음" if list(c)[0][0] == r["cd_trade"] else "다름"] += 1
print(f"{P} 줄 {len(G)}, 금액대조 시험(거래처 있는 줄): {dict(test)}")
out = []
for r in G:
    if not has(r):
        h, c = hist.get(key(r.get("nm_remark")), set()), cand(r)
        st = "넣기" if len(h) == 1 else ("금액하나" if len(c) == 1 else "금액여럿" if c else "없음")
        out.append({"date": r["da_date"], "no": r["no_acct"], "acct": r["cd_acctit"], "gubn": r.get("ty_gubn"), "remark": r.get("nm_remark"),
                    "상태": st, "후보": [list(x) for x in sorted(h if st == "넣기" else c, key=str)]})
json.dump(out, open(f"plan_{P}.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("빈 줄", len(out), dict(collections.Counter(o["상태"] for o in out)))
for o in out:
    print(o["date"], o["no"], o["acct"], o["gubn"], o["remark"], o["상태"], o["후보"][:3])
