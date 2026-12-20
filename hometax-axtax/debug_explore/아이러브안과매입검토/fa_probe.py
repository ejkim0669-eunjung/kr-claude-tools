# -*- coding: utf-8 -*-
"""아이러브안과 위하고 고정자산등록 화면 조사 (2026-12-19, ★읽기만 — 칸 입력·저장 버튼 안 누름, Esc 금지).
열린 아이러브안과 SmartA 탭의 메뉴 검색칸 → '고정자산등록' → 새 탭 → 그리드 칸 이름·줄 수, 화면 PNG."""
import re, sys, json
from playwright.sync_api import sync_playwright
sys.path.insert(0, r"C:\hometax-axtax")
from ilove_slip_axtax import open_screen

CDP = "http://127.0.0.1:9333"
SHOT = r"C:\Users\admin\AppData\Local\Temp\claude\s\208742458299\scratchpad\fa.png"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    tabs = [x for x in c.pages if "smarta.wehago.com" in x.url and "아이러브안과" in x.locator("body").inner_text()[:3000]]
    if len(tabs) > 1:
        raise SystemExit(f"아이러브안과 SmartA 탭 {len(tabs)}개 — 멈춤")
    sa = tabs[0] if tabs else open_screen(c)[0]
    fa = [x for x in c.pages if "SAAS" in x.url and "고정자산등록" in x.locator("body").inner_text()[:800]]
    if fa:
        nw = fa[0]
    else:
        box = sa.get_by_placeholder(re.compile("메뉴명을 입력"))
        box.click(); box.fill("고정자산등록"); sa.wait_for_timeout(1500)
        sug = sa.locator("a:visible,li:visible", has_text=re.compile(r"^\s*고정자산등록\s*$"))
        print("추천", sug.count())
        if not sug.count():
            raise SystemExit("메뉴 검색에 '고정자산등록' 없음")
        with c.expect_page(timeout=20000) as np:
            sug.first.click()
        nw = np.value; nw.wait_for_load_state("domcontentloaded"); nw.wait_for_timeout(8000)
    for b in nw.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click()
    nw.bring_to_front()
    print("주소", nw.url)
    print("제목 글", nw.locator("body").inner_text()[:400].replace("\n", " | "))
    print("버튼", [t.strip() for t in nw.locator("button:visible").all_inner_texts() if t.strip()][:60])
    info = nw.evaluate("""() => { try { const out = []; const gs = (window.Grids && Grids.getGrids) ? Grids.getGrids() : null;
        return gs ? gs.map(g => ({cols: g.getColumns().map(c => c.name + ':' + (c.header && c.header.text || '')), rows: g.getDataProvider().getRowCount()})) : 'Grids.getGrids 없음' } catch (e) { return String(e) } }""")
    print("그리드", json.dumps(info, ensure_ascii=False)[:3000])
    nw.screenshot(path=SHOT)
