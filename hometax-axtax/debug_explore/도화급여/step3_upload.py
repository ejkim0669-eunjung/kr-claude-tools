# -*- coding: utf-8 -*-
"""실제 업로드(2026-12-06 사용자 '실제 업로드'): 화면 조건이 2026.11 / 2. 급여+상여 / 2026.11.25 일 때만
기능 > 엑셀 불러오기 → 본급여 파일 넣기. 그 뒤 뜨는 창은 누르지 않고 글자·사진만 남김."""
import sys, os
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
OUT = os.path.dirname(os.path.abspath(__file__))
F = r"C:\Users\admin\Desktop\[안전폴더]128_도화구조 26년 11월 급여 입니다._261204\도화구조_2026-11_급여_업로드.xls"
WANT = ["2026.11", "2. 급여+상여", "2026.11.25"]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [pg for pg in c.pages if "SWSA0101" in pg.url][0]
    got = sa.locator("span.fakeinput:visible").all_inner_texts()[:3]
    if [g.strip() for g in got] != WANT:
        sys.exit(f"화면 조건이 다름: {got} — 멈춤")
    if not os.path.exists(F):
        sys.exit("업로드 파일 없음")
    sa.locator("button#collect").click(); sa.wait_for_timeout(1200)
    with sa.expect_file_chooser(timeout=10000) as fc:
        sa.locator("li", has_text="엑셀 불러오기").last.click()
    fc.value.set_files(F)
    sa.wait_for_timeout(6000)
    sa.screenshot(path=os.path.join(OUT, "업로드후.png"))
    dl = sa.locator(".WSC_LUXDraggableDialog:visible, [role=dialog]:visible, [class*=alert]:visible")
    print("창 수:", dl.count())
    for i in range(dl.count()):
        print("--- 창", i, dl.nth(i).inner_text()[:800])
