# 입력 뒤 대조(읽기만): 2026 일반전표 전체 ↔ 입력 전 저장본(gl_011.json) — 늘어난 줄이 입력표 N2~N5 뿐인지, 1/9 전표3 그대로인지
import sys, json, re, collections, openpyxl
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "케이엔태경이엔씨"
n = lambda v: int(float(v or 0))
key = lambda r: (str(r["da_date"]), str(r["cd_acctit"]), str(r["ty_gubn"]), n(r.get("mn_bungae1")), n(r.get("mn_bungae2")), str(r.get("cd_trade") or "")[-5:].lstrip("0"))
old = [r for r in json.load(open(r"C:\hometax-axtax\debug_explore\채권채무코드\전체빈줄\gl_011.json", encoding="utf-8")) if r.get("da_date")]
want = collections.Counter()
for r in openpyxl.load_workbook(r"C:\Users\admin\Desktop\케이엔태경이엔씨_건물토지_추가분개_20261225.xlsx", data_only=True)["입력표"].iter_rows(min_row=2, values_only=True):
    if r[0] and r[0] != "보류":
        c = r[2] == "차변"
        want[(r[1].replace("-", ""), r[3], "3" if c else "4", r[5] if c else 0, 0 if c else r[5], str(r[7]))] += 1
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    before = len(c.pages)
    sa = W.open_slip(c)
    print("탭", before, "→", len(c.pages))
    new = [r for r in W.show_period(sa, "0101", "1231") if r.get("da_date")]
a, b = collections.Counter(map(key, old)), collections.Counter(map(key, new))
plus, minus = b - a, a - b
print("줄", len(old), "→", len(new), "| 늘어난 줄", sum(plus.values()), "없어진 줄", sum(minus.values()))
print("입력표 8줄과 같음" if plus == want and not minus else "★다름")
for t, d in (("+", plus - want), ("-", minus), ("없음", want - plus)):
    for k in list(d)[:15]: print(t, k[0], k[1], k[2], "거래처", k[5])
s = [r for r in new if str(r["da_date"]) == "20260109" and str(r["no_acct"]) == "3"]
print("1/9 전표3 계정:", [r["cd_acctit"] for r in s])
f = lambda rows: sum(n(r.get("mn_bungae1")) - n(r.get("mn_bungae2")) for r in rows if str(r["cd_acctit"]) == "20200")
print("건물 증가 = 입력 합", f(new) - f(old) == sum(k[3] for k in want if k[1] == "20200"))
