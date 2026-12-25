# -*- coding: utf-8 -*-
"""읽기만: 바탕화면 '주식회사 <상호>_지방세과세증명_강남구' PDF ↔ 일반전표 json. cert(상호) → 소계별 [{세목,대상,금액,납부일}]. 그냥 돌리면 짝 후보 출력"""
import os, sys; sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from core import *
def cert(f):
    R, cur, tot = [], [], None
    with pdfplumber.open(glob.glob(f"C:/Users/admin/Desktop/주식회사 {f}_지방세과세증명_강남구_*.pdf")[0]) as p:
        for x in "\n".join(q.extract_text() for q in p.pages).split("\n"):
            if m := re.match(r"(\S+세(?:\(\S+\))?)(?: 자동차)? (\d{4}-\d\d) (정기분|신고분|수시분) \d+ ([\d,]+) 원", x): cur.append((m[1], m[2], int(m[4].replace(",", ""))))
            elif m := re.match(r"소 계 (.*?)([\d,]+) 원 (?:완납\(납부 : ([\d.]+)\)|(납기미도래))", x):
                t = int(m[2].replace(",", "")); assert sum(c[2] for c in cur) == t, (x, cur)
                R.append({"세목": "+".join(c[0] for c in cur), "부과": cur[0][1], "대상": m[1].strip() or "강남구 본점 사업장", "금액": t, "납부일": (m[3] or "").replace(".", "")}); cur = []
            elif m := re.match(r"합계 ([\d,]+) 원", x): tot = int(m[1].replace(",", ""))
    assert not cur and sum(r["금액"] for r in R) == tot, (cur, tot)
    return R
if __name__ == "__main__":
    for f in GL:
        gl = read(f)[1]; C = cert(f); print("=====", f, len(C), "건")
        for c in C:
            print("*", c["납부일"] or "납기전", c["세목"], c["대상"][:30], c["금액"])
            for g in gl:
                if amt(g) == c["금액"]: print("     ", g["da_date"], g["no_acct"], side(g), g["nm_acctit"], s(g["nm_trade"])[:16], s(g["nm_remark"])[:34])
        print("--- 장부의 지방세 같은 줄·세금과공과금 전부")
        for g in gl:
            t = s(g["nm_trade"]) + s(g["nm_remark"])
            if s(g["nm_acctit"]).startswith("세금과공과") or re.search(r"자동차세|면허세|취득세|등록세|구청|시청|위택스|이택스|지방소득", t): print("   ", g["da_date"], g["no_acct"], side(g), g["nm_acctit"], s(g["nm_trade"])[:16], s(g["nm_remark"])[:34], amt(g))
