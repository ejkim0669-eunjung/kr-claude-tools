# -*- coding: utf-8 -*-
"""한국대학봉사회: 최연우·김진영 줄 전부 + 매입매출장 청구 + 남은 줄 이름을 장부에서 찾기 (읽기만, 금액은 자릿수만)"""
import sys, os, json, re, collections
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..")))
import wehago_trade_code_axtax as T
gl = json.load(open(os.path.join(T.OUT, "전체빈줄", "gl_002.json"), encoding="utf-8"))
for r in gl:
    s = T.key(r.get("nm_remark")) + T.key(r.get("nm_trade"))
    if ("최연우" in s or "김진영" in s) and str(r["cd_acctit"])[:3] in ("120", "294", "108"):
        print(r["da_date"], r["no_acct"], r["cd_acctit"], r["ty_gubn"], r["nm_remark"], "->", r.get("cd_trade"), r.get("nm_trade"), "#%d" % (T.amt(r) % 9973))
d = json.load(open(os.path.join(T.OUT, "..", "장부점검", "자료", "002.json"), encoding="utf-8"))
print("매출 청구")
for s in d["sales"]:
    if s.get("ty_col") is None and re.search("최연우|김진영", str(s.get("nm_trade"))):
        print(s["da_date"], s.get("nm_item") or s.get("nm_goods") or "", s["cd_trade"], s["nm_trade"], "#%d" % (int(s.get("mn_sum") or 0) % 9973))
print("== 남은 줄 이름이 장부에 나오는 곳")
for w in ("예스코", "아리수", "도시가스", "가스료", "위니아", "이철현", "최문수", "박지희", "유진건업", "케이플래그", "서울재산", "재난보험", "세탁기", "도배", "에어컨"):
    c = collections.Counter((str(r["cd_acctit"]), r.get("nm_trade") or "(빈칸)") for r in gl if w in T.key(r.get("nm_remark")) + T.key(r.get("nm_trade")))
    print(w, c.most_common(8))
