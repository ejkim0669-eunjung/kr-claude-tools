# 현금영수증 매출: 전체 체크 → '일괄변경' 버튼을 눌러 뜨는 창의 글·입력칸·버튼만 읽는다('변경' 안 누름, 창은 닫기/취소 버튼으로). 금액 가림.
import sys, re, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, item, side = int(sys.argv[1]), sys.argv[2], sys.argv[3]
t = w.load_targets({row})[0]
since = f"2026{w.START_MONTH[t[1]]:02d}01"
SHOT = r"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\allchange.png"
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
        print("줄", len(rows), "상태", collections.Counter(r["st"] for r in rows), "대변", collections.Counter(r["daecd"] for r in rows).most_common(3),
              "품명=거래처", sum(1 for r in rows if r["remark"].strip() == r["nm"]))
        sc.evaluate("()=>Grids.getActiveGrid().checkAll(true)")
        print("체크", sc.evaluate("()=>Grids.getActiveGrid().getCheckedRows().length"))
        print("일괄 버튼", sc.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/일괄/.test(b.innerText)).map(b=>b.id+'='+b.innerText.trim())"))
        sc.locator("button#AllChange:visible").click(); sc.wait_for_timeout(2000)
        info = sc.evaluate(r"""()=>{const ds=[...document.querySelectorAll('div')].filter(d=>d.offsetParent&&/일괄변경/.test(d.innerText)&&d.querySelectorAll('button').length>=2&&d.innerText.length<1500);
            const d=ds.sort((a,b)=>a.innerText.length-b.innerText.length)[0]; if(!d) return null;
            return {txt:d.innerText, btn:[...d.querySelectorAll('button')].filter(b=>b.offsetParent).map(b=>(b.id||'')+'='+b.innerText.trim()),
              inp:[...d.querySelectorAll('input,select')].filter(i=>i.offsetParent).map(i=>i.tagName+'#'+i.id+' '+i.type+' '+(i.checked===true?'checked':'')+' ph='+(i.placeholder||''))}}""")
        if info:
            print("창 글", w.mask(info["txt"]).replace("\n", " / ")[:900]); print("창 버튼", info["btn"]); print("입력칸", info["inp"])
        sc.screenshot(path=SHOT)
        for name in (r"^\s*닫기\s*$", r"^\s*취소\s*$", r"^\s*닫기\(esc\)\s*$", r"^\s*취소\(esc\)\s*$"):
            b = sc.locator("button:visible", has_text=re.compile(name))
            if b.count() == 1:
                b.first.click(); print("닫음", name); break
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
