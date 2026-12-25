# -*- coding: utf-8 -*-
"""읽기만: 바탕화면 <상호>_국세납부내역증명 PDF ↔ 일반전표 json. read(상호) → (증명서 줄, 장부 줄). 인자 없이 돌리면 짝과 전표를 출력"""
import re, sys, json, glob, datetime as dt, collections
import pdfplumber
sys.stdout.reconfigure(encoding="utf-8")
GL = {"도화기술": "../도화기술_감가상각/gl_2026.json", "피티솔루션": "../피티솔루션_결산/gl_2026.json"}
n = lambda v: int(float(v or 0)); s = lambda v: str(v or "").strip(); D = lambda x: dt.date(int(str(x)[:4]), int(str(x)[4:6]), int(str(x)[6:8]))
def read(f):
    pay = []
    with pdfplumber.open(glob.glob(f"C:/Users/admin/Desktop/{f}_국세납부내역증명*.pdf")[0]) as p:
        for q in p.pages:
            L = q.extract_text().split("\n")
            for i, x in enumerate(L):
                m = re.match(r"(\d{4}-\d\d) (\S+) (\d{4}-\d\d-\d\d) ([\d,]+)$", x)
                if not m: continue
                k = [int(v.replace(",", "")) for v in (L[i-1] + " " + L[i+1]).split()]; t = int(m[4].replace(",", "")); assert sum(k) == t, (x, k)
                pay.append({"귀속": m[1], "세목": m[2], "납부일": m[3].replace("-", ""), "합계": t, "농특세": k[1]})
    return pay, [g for g in json.load(open(GL[f], encoding="utf-8")) if g.get("da_date")]
def slip(gl, g): return [x for x in gl if (x["da_date"], x["no_acct"]) == (g["da_date"], g["no_acct"])]
amt = lambda g: n(g["mn_bungae1"]) or n(g["mn_bungae2"])
side = lambda g: "차" if s(g["ty_gubn"]) in ("1", "3") else "대"
if __name__ == "__main__":
    for f in GL:
        pay, gl = read(f); print("=====", f, len(pay), "건")
        for p in sorted(pay, key=lambda p: p["납부일"]):
            near = [g for g in gl if abs((D(g["da_date"]) - D(p["납부일"])).days) <= 5]; c = [g for g in near if amt(g) == p["합계"]]
            print("*", p["납부일"], p["귀속"], p["세목"], p["합계"], "농특", p["농특세"], "| 같은 금액", len(c))
            ks = {(g["da_date"], g["no_acct"]) for g in c}
            if not ks: c = [g for g in near if re.search("세무서|국세|부가|법인세|소득세|원천|예수|종합부동산|농특|농어촌", s(g["nm_trade"]) + s(g["nm_remark"]) + s(g["nm_acctit"])) and amt(g) > 5000]
            for g in (slip(gl, c[0]) if len(ks) == 1 else c)[:14]: print("     ", g["da_date"], g["no_acct"], side(g), g["cd_acctit"], g["nm_acctit"], s(g["nm_trade"])[:16], s(g["nm_remark"])[:30], amt(g))
        print("--- 세금 계정 전부(13600 25400 26100 99800)")
        for g in gl:
            if s(g["cd_acctit"]) in ("13600", "26100", "99800") or (s(g["cd_acctit"]) == "25400" and side(g) == "차" and amt(g) > 100000): print("   ", g["da_date"], g["no_acct"], side(g), g["cd_acctit"], g["nm_acctit"], s(g["nm_trade"])[:14], s(g["nm_remark"])[:28], amt(g))
