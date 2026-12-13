# 통장 '중복' 필터 → 한 줄 체크 → '일괄변경' 창 내용 읽기 → 취소(바꾸지 않음). 사용: python -I debug_explore\bank_bulk_probe.py 계좌번호(1부터)
import sys, re; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
M = lambda s: re.sub(r"\d{3,}", "999", re.sub(r"\s+", " ", s))[:400]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    sc = [x for x in ctx.pages if "SAAC0107" in x.url][-1]; sel = sc.locator("select:visible").first
    with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
        sel.select_option(index=int(sys.argv[1]) - 1)
    sc.wait_for_timeout(2000)
    w.bank_filter(sc, "중복")
    rows = sc.evaluate(w.BANK_ROWS, "") or []
    print("중복 필터 줄", len(rows), [r["st"] for r in rows])
    if not rows: raise SystemExit
    sc.evaluate("()=>{const g=Grids.getActiveGrid(); g.checkAll(false); g.checkRow(0,true,false,true)}")
    print("체크", sc.evaluate("()=>Grids.getActiveGrid().getCheckedRows().length"))
    b = sc.locator("button:visible, a:visible, span:visible", has_text=re.compile(r"일괄\s*변경"))
    print("일괄변경 후보", [(x.evaluate("e=>e.tagName"), M(x.inner_text()), x.get_attribute("id")) for x in b.all()][:10])
    bb = sc.locator("button:visible", has_text=re.compile(r"^\s*일괄\s*변경")).first
    bb.click(); sc.wait_for_timeout(1500)
    for d in sc.locator(".WSC_LUXDraggableDialog:visible, .LUX_basic_dialog:visible, [role=dialog]:visible, .dialog_wrap:visible").all():
        print("창:", M(d.inner_text()))
        print("  입력:", [(i.get_attribute("type"), i.get_attribute("id"), i.get_attribute("name"), i.get_attribute("value")) for i in d.locator("input").all()][:20])
        print("  라벨:", [M(l.inner_text()) for l in d.locator("label").all()][:20])
        print("  버튼:", [M(x.inner_text()) for x in d.locator("button").all()])
    # 취소로 닫기
    c = sc.locator("button:visible", has_text=re.compile(r"^\s*취소"))
    if c.count(): c.last.click(); sc.wait_for_timeout(800); print("취소 누름")
    sc.evaluate("()=>Grids.getActiveGrid().checkAll(false)")
