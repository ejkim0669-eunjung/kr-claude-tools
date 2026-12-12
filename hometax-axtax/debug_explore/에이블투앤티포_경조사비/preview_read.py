# 읽기: 업로드 창 미리보기 표(행 40개인 그리드) 값 읽어 입력표와 대조. 키보드·확인 안 씀
import sys, os, json, openpyxl
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
D = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(os.path.expanduser("~"), "Desktop", "에이블투앤티포_경조사비_입력표_20261211.xlsx")
src = [r for r in openpyxl.load_workbook(SRC)["입력표"].iter_rows(min_row=2, values_only=True) if r[0]]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = [pg for pg in c.pages if "SABK0102" in pg.url and "11246038" in pg.url][0]
    writes = []
    sa.on("request", lambda r: writes.append(r.url) if r.method in ("POST", "PUT", "DELETE") else None)
    rows = sa.evaluate("() => { const g=Grids.getActiveGrid(); const dp=g.getDataProvider(); return {n: dp.getRowCount(), rows: dp.getJsonRows(0,-1)}; }")
    if rows["n"] != 40:   # 아직 본 화면 그리드면 미리보기 표 칸 하나 클릭(값 안 바꿈)
        sa.mouse.click(1000, 450); sa.wait_for_timeout(800)
        rows = sa.evaluate("() => { const g=Grids.getActiveGrid(); const dp=g.getDataProvider(); return {n: dp.getRowCount(), rows: dp.getJsonRows(0,-1)}; }")
    print("행 수", rows["n"]); r0 = rows["rows"][0] if rows["rows"] else {}
    print("칸", list(r0.keys())[:40])
    json.dump(rows["rows"], open(os.path.join(D, "미리보기_행.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("저장 요청", len(writes))
