# 중복전표 줄: '일괄변경기능' 메뉴 항목, 전표상태 열 편집 가능 여부, 오른쪽 클릭 메뉴 읽기(아무것도 고르지 않음).
import sys, re; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, item, side = int(sys.argv[1]), sys.argv[2], sys.argv[3]
SHOT = r"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\dup_menu.png"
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
        w.cc_prepare(sc, side, mmdd)
        sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        dup = [r for r in sc.evaluate(w.CC_ROWS) or [] if r["st"] == "4"]
        cols = sc.evaluate("""()=>{const g=Grids.getActiveGrid();return g.getColumns().map(c=>c.fieldName+':'+(c.header&&c.header.text||'')+(c.editable===false?'(편집X)':'')+(c.visible===false?'(숨김)':''))}""")
        print("열", [c for c in cols if re.search(r"jung|stat|상태|chk|yn_", c)])
        ci = sc.evaluate("""()=>{const g=Grids.getActiveGrid();const c=g.columnByField('ty_jungstat');if(!c) return null;
            return {editable:c.editable, readOnly:c.readOnly, editor:JSON.stringify(c.editor||null).slice(0,300), values:JSON.stringify(c.values||null).slice(0,200), labels:JSON.stringify(c.labels||null).slice(0,300),
              lookup:c.lookupDisplay, styles:JSON.stringify(c.styles||{}).slice(0,200), btn:c.button, opt:JSON.stringify(g.getEditOptions?g.getEditOptions():null).slice(0,300)}}""")
        print("상태열", ci)
        for nm in ("전표상태 안내", "참고사항", "안내"):
            bb = sc.locator("button:visible", has_text=re.compile(rf"^\s*{nm}\s*$"))
            if bb.count():
                bb.first.click(); sc.wait_for_timeout(800)
        txt = sc.evaluate("""()=>[...document.querySelectorAll('div,p,li')].filter(e=>e.offsetParent&&/중복/.test(e.innerText)&&e.innerText.length<1500).sort((a,b)=>a.innerText.length-b.innerText.length).slice(0,6).map(e=>e.innerText)""")
        for x in txt: print("중복 안내:", re.sub(r"\d", "9", x).replace(chr(10), " / ")[:600])
        sc.screenshot(path=SHOT)
        raise SystemExit
        b = sc.locator("button:visible", has_text=re.compile(r"^\s*일괄변경기능\s*$"))
        b.first.click(); sc.wait_for_timeout(1000)
        menu = sc.evaluate("""()=>[...document.querySelectorAll('li,a,button,span')].filter(e=>e.offsetParent&&e.children.length===0&&/변경|상태|제외|가능|중복|확정/.test(e.innerText)&&e.innerText.length<30).map(e=>e.tagName+':'+e.innerText.trim())""")
        print("메뉴", menu)
        sc.screenshot(path=SHOT)
        b.first.click(); sc.wait_for_timeout(600)
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
