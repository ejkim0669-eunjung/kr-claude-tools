# -*- coding: utf-8 -*-
"""읽기만: 코드변환 창 변경후 거래처 칸에 이름을 쳐서 추천 목록 글만 읽고 취소. 저장 요청 나가면 멈춤."""
import sys, json
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_research_salary_axtax as W, wehago_code_convert_axtax as C
from playwright.sync_api import sync_playwright
sys.stdout.reconfigure(encoding="utf-8")
name = sys.argv[1]
W.FIRM = "에이블투앤티포"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    rows = W.show_period(sa, "1006", "1006")
    puts = []
    sa.on("request", lambda r: puts.append(r.url) if r.method in ("PUT", "POST", "DELETE") and "sabk0102" in r.url else None)
    sa.evaluate("() => { const g = Grids.getActiveGrid(); g.checkAll(false); g.checkRow(0, true); }"); sa.wait_for_timeout(800)
    sa.locator("button#Trans").filter(visible=True).first.evaluate("e => e.click()"); sa.wait_for_timeout(2000)
    f = sa.locator("span.fakeinput", has_text="거래처코드, 거래처명으로 검색").filter(visible=True)
    print("칸", f.count())
    f.nth(1).click(); sa.wait_for_timeout(600)
    sa.keyboard.insert_text(name); sa.wait_for_timeout(1200)
    sa.keyboard.press("Enter"); sa.wait_for_timeout(2000)
    print("포커스", sa.evaluate("() => document.activeElement.id"))
    txt = sa.evaluate("""() => [...document.querySelectorAll('.WSC_LUXDialog, [role=dialog], .dialog_wrap, .LUX_basic_layer')].filter(e=>e.offsetParent).map(e=>e.innerText).join('\\n=====\\n')""")
    print(txt[:3000])
    try:
        g = sa.evaluate("() => { const gs = Grids.getActiveGrid(); return gs.getDataProvider().getJsonRows(0, 30); }")
        print("활성그리드 줄", json.dumps(g, ensure_ascii=False)[:1500])
    except Exception as e: print("그리드 못읽음", e)
    b = [x for x in sa.locator("button:not(.SAOverConfirm)").filter(visible=True).all() if x.inner_text().strip().startswith("취소")]
    print("추천목록 취소버튼", len(b))
    if b: b[-1].evaluate("e => e.click()"); sa.wait_for_timeout(800)   # Esc 금지(위하고 추가입력)
    C.foot(sa, "취소"); sa.wait_for_timeout(1000)
    sa.evaluate("() => Grids.getActiveGrid().checkAll(false)")
    print("쓰기 요청", puts)
