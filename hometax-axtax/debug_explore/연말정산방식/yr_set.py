"""SmartA 급여 머리 연도 확인·되돌리기: python -I yr_set.py 명단번호 [연도]  (연도 없으면 보기만)"""
import sys, re
sys.path.insert(0, r"C:\hometax-axtax"); sys.path.insert(0, r"C:\hometax-axtax\debug_explore\연말정산방식")
import openpyxl
from playwright.sync_api import sync_playwright
from axtax_common import CDP, wehago_main, open_smarta
from wehago_yearend_check_axtax import LIST
sys.stdout.reconfigure(encoding="utf-8")
k = int(sys.argv[1])
rows = list(openpyxl.load_workbook(LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True))
biz = re.sub(r"\D", "", str(rows[k - 1][3] or ""))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    with open_smarta(c, wehago_main(c), biz, quick="급여") as sa:
        for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
        yb = sa.locator("button.ls_roundselect_btn:visible").first
        print("지금 연도", yb.inner_text().strip())
        if len(sys.argv) > 2:
            from ye_lib import hr_year
            print('바꾸기 전', hr_year(sa, int(sys.argv[2])), '→ 지금', yb.inner_text().strip())
