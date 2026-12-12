# -*- coding: utf-8 -*-
"""업로드 창 열고 파일 넣기 → 1줄(제목) 클릭 → ② 엑셀제목설정 → ③ 내용만 읽음. '확인' 누르지 않음."""
import sys, os
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
OUT = os.path.dirname(os.path.abspath(__file__))
F = r"C:\Users\admin\Desktop\[안전폴더]128_도화구조 26년 11월 급여 입니다._261204\도화구조_2026-11_급여_업로드.xls"
WANT = ["2026.11", "2. 급여+상여", "2026.11.25"]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [pg for pg in c.pages if "SWSA0101" in pg.url][0]
    got = [g.strip() for g in sa.locator("span.fakeinput:visible").all_inner_texts()[:3]]
    if got != WANT:
        sys.exit(f"화면 조건이 다름: {got} — 멈춤")
    sa.locator("button#collect").click(); sa.wait_for_timeout(1200)
    with sa.expect_file_chooser(timeout=10000) as fc:
        sa.locator("li", has_text="엑셀 불러오기").last.click()
    fc.value.set_files(F)
    sa.wait_for_timeout(5000)
    dlg = sa.locator(".WSC_LUXDraggableDialog:visible").filter(has_text="엑셀업로드")
    if dlg.count() != 1:
        sys.exit("업로드 창이 안 뜸")
    cell = dlg.get_by_text("사원코드", exact=True)
    print("사원코드 칸 수:", cell.count())
    cell.first.click(); sa.wait_for_timeout(1000)
    sa.screenshot(path=os.path.join(OUT, "제목고름.png"))
    dlg.get_by_text("엑셀제목설정").click(); sa.wait_for_timeout(2500)
    sa.screenshot(path=os.path.join(OUT, "제목설정후.png"))
    t = dlg.inner_text()
    k = t.find("③")
    print(t[k:k + 1500] if k >= 0 else t[-1500:])
