"""새 급여대장 엑셀 ↔ 옛 엑셀 셀 비교 + 위하고 현재값 ↔ 업로드 파일 칸 대조 (읽기만).
사용: python -I compare_new.py 새엑셀 옛엑셀 업로드.xls YYYY-MM YYYYMMDD   (금액은 찍지 않음, 차이는 json 으로)"""
import sys, os, json, openpyxl
sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, r"C:\hometax-axtax")
new, old, up, ym, day = sys.argv[1:6]
a, b = (openpyxl.load_workbook(f, data_only=True) for f in (new, old))
print("시트 새:", a.sheetnames, "/ 옛:", b.sheetnames)
diff = []
for s in a.sheetnames:
    if s not in b.sheetnames: continue
    x, y = a[s], b[s]
    n = [(c.coordinate, y[c.coordinate].value, c.value) for r in x.iter_rows(max_row=max(x.max_row, y.max_row), max_col=max(x.max_column, y.max_column)) for c in r
         if (c.value or 0) != (y[c.coordinate].value or 0)]
    print(f"  {s}: 다른 칸 {len(n)}", [t[0] for t in n[:40]])
    diff += [(s, k, str(o), str(v)) for k, o, v in n]
json.dump(diff, open(os.path.join(os.path.dirname(os.path.abspath(new)), "차이.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
import dohwa_payroll_wehago_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM, W.SEARCH = W.FIRMS["대진메탈"]["name"], W.FIRMS["대진메탈"]["search"]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    pg = [q for q in c.pages if "wehago.com/#/main" in q.url][0]
    bad, n, k = W.cell_check(c, pg, *map(int, ym.split("-")), day, "2", os.path.abspath(up))
print(f"위하고 ↔ 새 엑셀: {n}명 × {k}항목 →", bad or "전부 같음")
