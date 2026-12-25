# -*- coding: utf-8 -*-
"""한국대학봉사회: 예스코·가스 줄과 최연우/김진영 미수금 잔액 확인 (읽기만, 금액은 끝자리 대신 표식)"""
import sys, os, json, re, collections
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..")))
import wehago_trade_code_axtax as T
gl = json.load(open(os.path.join(T.OUT, "전체빈줄", "gl_002.json"), encoding="utf-8"))
tag = lambda a: "#%d" % (a % 9973)
for r in gl:
    s = T.key(r.get("nm_remark")) + T.key(r.get("nm_trade"))
    if re.search("예스코|가스", s) and str(r["cd_acctit"])[:3] in ("253", "815"):
        print(r["da_date"], r["no_acct"], r["cd_acctit"], r["ty_gubn"], r["nm_remark"], "->", r.get("cd_trade"), r.get("nm_trade"), tag(T.amt(r)))
d = json.load(open(os.path.join(T.OUT, "..", "장부점검", "자료", "002.json"), encoding="utf-8"))
print("매입매출장 예스코")
for s in d["sales"]:
    if s.get("ty_col") is None and "예스코" in str(s.get("nm_trade")):
        print(s["da_date"], s["ty_mth"], s["cd_trade"], s["nm_trade"], tag(int(s.get("mn_sum") or 0)))
print("미수금 일반전표 차-대 (매출 청구분은 매입매출전표라 빠짐)")
for c in ("0000001012", "0000001052"):
    L = [r for r in gl if str(r["cd_acctit"]).startswith("120") and T.code10(r.get("cd_trade")) == c]
    by = collections.Counter()
    for r in L: by[tag(T.amt(r))] += 1 if str(r["ty_gubn"]) in "135" else -1
    print(c, len(L), dict(by))
