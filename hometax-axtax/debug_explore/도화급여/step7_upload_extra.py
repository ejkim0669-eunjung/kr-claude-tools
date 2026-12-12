# -*- coding: utf-8 -*-
"""실제 업로드(2026-12-06 사용자 '특근 실제 업로드'): 2026.11 / 5. 추급 / 2026.11.25 에 특근추급 파일.
멈춤 조건: 화면 조건 다름, ③에 특근수당 연결 없음, 사원코드연결에 연결 안 된 사원 있음, 모르는 창."""
import sys, os
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
OUT = os.path.dirname(os.path.abspath(__file__))
F = r"C:\Users\admin\Desktop\[안전폴더]128_도화구조 26년 11월 급여 입니다._261204\도화구조_2026-11_특근추급_업로드.xls"
WANT = ["2026.11", "5. 추급", "2026.11.25"]
D = ".WSC_LUXDraggableDialog:visible, .WSC_LUXDialog:visible"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [pg for pg in c.pages if "SWSA0101" in pg.url][0]
    got = [g.strip() for g in sa.locator("span.fakeinput:visible").all_inner_texts()[:3]]
    if got != WANT:
        sys.exit(f"화면 조건이 다름: {got}")
    sa.locator("button#collect").click(); sa.wait_for_timeout(1200)
    with sa.expect_file_chooser(timeout=10000) as fc:
        sa.locator("li", has_text="엑셀 불러오기").last.click()
    fc.value.set_files(F); sa.wait_for_timeout(5000)
    dlg = sa.locator(".WSC_LUXDraggableDialog:visible").filter(has_text="엑셀업로드")
    if dlg.count() != 1:
        sys.exit("업로드 창 안 뜸")
    dlg.get_by_text("사원코드", exact=True).first.click(); sa.wait_for_timeout(1000)
    dlg.get_by_text("엑셀제목설정").click(); sa.wait_for_timeout(2500)
    t = dlg.inner_text(); t3 = t[t.find("③"):]
    lines = [x.strip() for x in t3.split("\n") if x.strip() and x.strip() != "코드도움 열기"]
    print("③ 연결:", lines[1:lines.index("WEHAGO")][:8], "→", lines[lines.index("WEHAGO") + 1:][:6])
    if lines.count("특근수당") < 2:
        sys.exit("특근수당 연결 안 됨 — 멈춤 (업로드 창 열린 채)")
    sa.screenshot(path=os.path.join(OUT, "추급_제목설정.png"))
    dlg.locator("button:visible", has_text="확인").last.click(); sa.wait_for_timeout(5000)
    link = sa.locator(D).filter(has_text="사원코드연결")
    if link.count() and "데이터가 없습니다" not in link.first.inner_text():
        sa.screenshot(path=os.path.join(OUT, "추급_사원연결.png"))
        sys.exit("연결 안 된 사원 있음 — 멈춤")
    a = sa.locator(D).filter(has_text="제외하고 변환됩니다")
    if a.count() != 1:
        sys.exit("변환 안내 창 없음 — 멈춤: " + " / ".join(sa.locator(D).all_inner_texts())[:300])
    a.locator("button", has_text="확인").click(); sa.wait_for_timeout(5000)
    z = sa.locator(D).filter(has_text="삭제후 업로드됩니다")
    if z.count() == 1:
        z.locator("button", has_text="확인").click(); sa.wait_for_timeout(10000)
    rest = sa.locator(D)
    print("남은 창:", [rest.nth(i).inner_text()[:200].replace("\n", " / ") for i in range(rest.count())])
    sa.screenshot(path=os.path.join(OUT, "추급_업로드완료.png"))
