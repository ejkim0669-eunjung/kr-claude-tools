# -*- coding: utf-8 -*-
"""업로드 뒤 조회 → 오른쪽 '전체사원' 항목별 합계(data_3 급여, data_4 공제)를 업로드 파일 열 합계와 대조. 금액은 출력 안 함(자릿수만)."""
import sys, os, json, tempfile
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from playwright.sync_api import sync_playwright
from dohwa_payroll_upload_axtax import excel_convert, n
OUT = os.path.dirname(os.path.abspath(__file__))
F = sys.argv[1]
WANT = sys.argv[2:5]   # 화면 조건 3개

tmp = tempfile.mkdtemp(); x = os.path.join(tmp, "u.xlsx")
excel_convert(F, x, 51)
ws = openpyxl.load_workbook(x).active
heads = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
exp = {h: sum(n(ws.cell(r, c + 1).value) for r in range(2, ws.max_row + 1)) for c, h in enumerate(heads) if c >= 5}
people = ws.max_row - 1

with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [pg for pg in c.pages if "SWSA0101" in pg.url][0]
    got = [g.strip() for g in sa.locator("span.fakeinput:visible").all_inner_texts()[:3]]
    if got != WANT:
        sys.exit(f"화면 조건이 다름: {got}")
    with sa.expect_response(lambda r: "/swsa0101/pay/" in r.url, timeout=20000) as rr:
        sa.get_by_role("button", name="조회", exact=True).click()
    sa.wait_for_timeout(2000)
    j = rr.value.json()
    sa.screenshot(path=os.path.join(OUT, "검증조회_" + WANT[1][:1] + ".png"))
json.dump(j, open(os.path.join(OUT, "검증조회_" + WANT[1][:1] + ".json"), "w", encoding="utf-8"), ensure_ascii=False)
w = {}
for row in j.get("data_3", []):
    k = str(row.get("nm_allow") or row.get("nm_pay") or row.get("nm_item") or "").strip()
    w[k] = w.get(k, 0) + round(float(row.get("am_tax") or 0))
for row in j.get("data_4", []):
    k = str(row.get("nm_deduct") or "").strip()
    w[k] = w.get(k, 0) + round(float(row.get("am_deductpay") or 0))
print("data_3 키:", list(j["data_3"][0].keys()) if j.get("data_3") else "없음")
alias = {"지방소득세": "지방소득세", "장기요양보험료": "장기요양보험료"}
bad = 0
for k, v in exp.items():
    if k in ("지급액계", "공제액계", "차인지급액") or not v:
        continue
    g = w.get(k)
    ok = g == v
    bad += not ok
    print(f"{'같음' if ok else '다름'}  {k}: 파일 {len(str(v))}자리 / 위하고 {'없음' if g is None else str(len(str(g))) + '자리'}")
extra = [k for k, v in w.items() if v and k not in exp]
print("위하고에만 있는 항목:", extra)
print("업로드 사원 수:", people, " / 결과:", "전부 같음" if not bad and not extra else f"다름 {bad}개")
