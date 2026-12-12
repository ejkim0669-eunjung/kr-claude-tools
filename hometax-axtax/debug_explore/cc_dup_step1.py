# 사용자 시연 1: 중복전표 줄 체크 → '일괄변경기능' 클릭 → 뜬 메뉴 글·버튼 읽고 찍기(아무것도 안 고름). 창이면 취소/닫기 버튼으로 닫음.
import sys, re; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, item, side = int(sys.argv[1]), sys.argv[2], sys.argv[3]
SHOT = r"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\dup_step1.png"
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
        print("중복", len(dup), "체크", sc.evaluate(w.CHECK_KEYS, [r["key"] for r in dup]))
        b = sc.locator("button", has_text=re.compile(r"^\s*일괄변경기능\s*$"))
        info = b.evaluate_all("bs=>bs.map(b=>{const r=b.getBoundingClientRect();return {x:r.x,y:r.y,w:r.width,h:r.height,vis:!!b.offsetParent,cls:b.className.slice(0,60)}})")
        print("버튼", info)
        bb = [i for i in info if i["vis"] and i["w"] > 0]
        if len(bb) != 1: raise SystemExit("버튼 위치 모름")
        before = set(sc.evaluate("""()=>[...document.querySelectorAll('li,a,button,label,span,div')].filter(e=>e.offsetParent&&e.children.length===0&&e.innerText.trim()&&e.innerText.length<40)
            .map(e=>{const r=e.getBoundingClientRect();return e.tagName+'@'+Math.round(r.x)+','+Math.round(r.y)+':'+e.innerText.trim()})"""))
        b.filter(visible=True).first.scroll_into_view_if_needed(); b.filter(visible=True).first.click(timeout=8000); sc.wait_for_timeout(1500)
        sc.screenshot(path=SHOT)
        after = sc.evaluate("""()=>[...document.querySelectorAll('li,a,button,label,span,div')].filter(e=>e.offsetParent&&e.children.length===0&&e.innerText.trim()&&e.innerText.length<40)
            .map(e=>{const r=e.getBoundingClientRect();return e.tagName+'@'+Math.round(r.x)+','+Math.round(r.y)+':'+e.innerText.trim()})""")
        print("새로 뜬 글", [a for a in after if a not in before])
        if len(sys.argv) > 4 and sys.argv[4] == "step2":
            before2 = set(after)
            st0 = sc.evaluate(w.CC_ROWS)
            sc.locator("span:visible", has_text=re.compile(r"^\s*거래처명을품명으로일괄변경\s*$")).first.click(timeout=8000); sc.wait_for_timeout(2500)
            sc.screenshot(path=SHOT.replace(".png", "_2.png"))
            after2 = sc.evaluate("""()=>[...document.querySelectorAll('li,a,button,label,span,div')].filter(e=>e.offsetParent&&e.children.length===0&&e.innerText.trim()&&e.innerText.length<60)
            .map(e=>{const r=e.getBoundingClientRect();return e.tagName+'@'+Math.round(r.x)+','+Math.round(r.y)+':'+e.innerText.trim()})""")
            print("2단계 새로 뜬 글", [re.sub(r"\d", "9", a) for a in after2 if a not in before2][:30])
            dlg = sc.evaluate("""()=>{const ds=[...document.querySelectorAll('div')].filter(d=>d.offsetParent&&d.querySelectorAll('button').length>=1&&/확인|취소/.test(d.innerText)&&d.innerText.length<800&&getComputedStyle(d).position!=='static');
                const d=ds.sort((a,b)=>a.innerText.length-b.innerText.length)[0]; return d?d.innerText:null}""")
            print("창", re.sub(r"\d", "9", dlg or "").replace(chr(10), " / ")[:500])
            sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}) if not dlg else None
            st1 = {r["key"]: r for r in sc.evaluate(w.CC_ROWS) or []}
            print("중복 줄 지금", [(st1[d["key"]]["st"], "품명=거래처" if st1[d["key"]]["remark"].strip()==st1[d["key"]]["nm"] else "품명 다름") for d in dup if d["key"] in st1])
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
