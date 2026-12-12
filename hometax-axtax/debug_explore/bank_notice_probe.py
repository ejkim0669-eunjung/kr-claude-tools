# 통장 화면 '통장 이상 데이터 확인' 창 조사(보내지 않음): 창 전문(긴 숫자 가림)·버튼, 찍기 → 창 닫기 버튼 → 기간 맞추고 조회 → 계좌별 상태 수·미전송 줄 날짜.
import sys, re, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row = int(sys.argv[1])
SHOT = r"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\bank_notice.png"
t = w.load_targets({row})[0]
mmdd = w.OPEN_DAY.get(row) or f"{w.START_MONTH[t[1]]:02d}01"
g = lambda s: re.sub(r"\d{5,}|\d{1,3}(,\d{3})+", "#", s or "")
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa)
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[0] == "통장"][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
        d = sc.locator(".WSC_LUXDraggableDialog:visible")
        print("창 수", d.count())
        if d.count():
            print("창 글:", g(d.first.inner_text()).replace("\n", " / ")[:1500])
            print("창 버튼", [b.strip() for b in d.first.locator("button").all_inner_texts() if b.strip()])
        sc.screenshot(path=SHOT)
        if len(sys.argv) > 2 and sys.argv[2] == "ok" and d.count() == 1 and "2026" not in d.first.inner_text():
            rows0 = d.first.evaluate("e=>{const g=Grids.getActiveGrid();return g?g.getItemCount():null}")
            print("창 목록 줄", rows0)
            d.first.locator("button", has_text=re.compile(r"^\s*확인\s*$")).click(); sc.wait_for_timeout(1500)
            print("확인 뒤 창 수", sc.locator(".WSC_LUXDraggableDialog:visible").count(), "기간칸", sc.locator("div.period_wrap .fake_inputbox:visible").count())
            sc.close()
            with ctx.expect_page(timeout=20000) as np2: el.nth(k).click()
            s2 = np2.value; s2.wait_for_load_state("domcontentloaded"); s2.wait_for_timeout(6000)
            d2 = s2.locator(".WSC_LUXDraggableDialog:visible")
            print("다시 연 창 수", d2.count(), "같은 글", d2.count() and g(d2.first.inner_text())[:200] == g(d.first.inner_text() if False else "")[:0] or "", "목록 줄", d2.first.evaluate("e=>{const g=Grids.getActiveGrid();return g?g.getItemCount():null}") if d2.count() else None)
            if d2.count(): d2.first.locator("button", has_text=re.compile(r"^\s*확인\s*$")).click()
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
