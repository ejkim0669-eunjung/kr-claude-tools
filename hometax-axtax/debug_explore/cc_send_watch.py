# 카드·현금: 가능 줄 체크 → SendSlip → 첫 '확인' 까지만 누르고, 그 뒤 떠 있는 창 글·버튼을 읽는다(전표전송(Tab)은 안 누름). 금액 가림.
import sys, re, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, item, side = int(sys.argv[1]), sys.argv[2], sys.argv[3]
t = w.load_targets({row})[0]
since = f"2026{w.START_MONTH[t[1]]:02d}01"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa)
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[:2] == (item, side)][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
        w.cc_prepare(sc, side, since[4:])
        sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        rows = sc.evaluate(w.CC_ROWS) or []
        ok = [r["i"] for r in rows if r["st"] == "1" and r["da"] >= since]
        sc.evaluate("ids=>{const g=Grids.getActiveGrid(); g.checkAll(false); ids.forEach(i=>g.checkRow(i,true,false,true))}", ok)
        print("체크", sc.evaluate("()=>Grids.getActiveGrid().getCheckedRows().length"), "/", len(ok))
        sc.locator("button#SendSlip:visible").click()
        print("첫 창", w.click_dialog(sc, r"^\s*확인\s*$")[:150])
        sc.wait_for_timeout(4000)
        info = sc.evaluate(r"""()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&b.closest('[class*=Dialog],[class*=dialog],[class*=popup],[class*=layer]')).map(b=>{
            const d=b.closest('[class*=Dialog],[class*=dialog],[class*=popup],[class*=layer]'); return b.innerText.trim()+' @ '+d.innerText.slice(0,1200)})""")
        for x in info[1:2]:
            print("창 버튼", w.mask(x).replace("\n", " / "))
        sc.screenshot(path=r"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\cc_send.png")
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
