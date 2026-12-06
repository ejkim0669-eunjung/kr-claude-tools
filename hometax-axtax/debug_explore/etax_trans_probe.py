# 전자세금계산서: 확정가능 체크 → #TRANS → 뜨는 창 글·버튼 읽고 찍기 → 닫기/취소 버튼으로 닫음. '전표전송(Tab)' 안 누름. 숫자 9로 가림.
import sys, re, time; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, item, side = int(sys.argv[1]), sys.argv[2], sys.argv[3]
SHOT = r"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\etax_trans.png"
t = w.load_targets({row})[0]
mmdd = w.OPEN_DAY.get(row) or f"{w.START_MONTH[t[1]]:02d}01"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa)
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[:2] == (item, side)][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
        w.set_start(sc, mmdd)
        q = w.query(sc, w.SIMPLE[item]); print("줄", q["n"], "확정가능", len(q["ok"]))
        t1 = time.time(); sc.evaluate("ids=>{const g=Grids.getActiveGrid(); g.checkAll(false); g.checkRows(ids,true)}", q["ok"]); print("checkRows", round(time.time()-t1, 1), "초")
        print("체크", sc.evaluate("()=>Grids.getActiveGrid().getCheckedRows().length"))
        sc.screenshot(path=SHOT.replace(".png", "_before.png"))
        print("버튼들", sc.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&b.innerText.trim()).map(b=>(b.id||'-')+'='+b.innerText.trim().slice(0,12))"))
        print("TRANS 있음", sc.locator("button#TRANS").count(), "보임", sc.locator("button#TRANS:visible").count())
        if not sc.locator("button#TRANS:visible").count(): raise SystemExit("TRANS 안 보임 — 멈춤")
        t0 = time.time(); sc.locator("button#TRANS:visible").click(timeout=15000); print("TRANS 클릭", round(time.time()-t0, 1), "초")
        for s in range(30):
            sc.wait_for_timeout(1000)
            btn = [b.strip() for b in sc.locator("button:visible").all_inner_texts() if b.strip()]
            if any(re.search(r"전표전송\(Tab\)|확인\(Tab\)|닫기|취소", b) for b in btn): break
        print("기다림", s + 1, "초, 버튼", [b for b in btn if len(b) < 15][-12:])
        info = sc.evaluate(r"""()=>{const ds=[...document.querySelectorAll('div')].filter(d=>d.offsetParent&&/전표전송/.test(d.innerText)&&d.querySelectorAll('button').length>=2&&d.innerText.length<3000);
            const d=ds.sort((a,b)=>a.innerText.length-b.innerText.length)[0]; return d?d.innerText:null}""")
        print("창 글:", re.sub(r"\d", "9", info or "").replace("\n", " / ")[:1200])
        sc.screenshot(path=SHOT)
        for name in (r"^\s*취소\s*$", r"^\s*닫기\s*$", r"^\s*닫기\(esc\)\s*$", r"^\s*취소\(esc\)\s*$", r"^\s*전송취소\s*$"):
            b = sc.locator("button:visible", has_text=re.compile(name))
            if b.count() == 1:
                b.first.click(); print("닫음", name); break
        sc.wait_for_timeout(1500)
        print("닫은 뒤 확정가능", len(w.query(sc, w.SIMPLE[item])["ok"]))
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
