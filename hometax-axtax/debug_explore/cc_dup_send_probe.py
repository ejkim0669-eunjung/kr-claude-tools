# 중복전표(4) 줄만 체크 → #SendSlip → 첫 창 글 → '확인' → 둘째 창 글·체크칸 전부 읽고 찍기 → '전송취소'. 전표전송(Tab) 안 누름. 숫자 9로 가림.
import sys, re, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, item, side = int(sys.argv[1]), sys.argv[2], sys.argv[3]
SHOT = r"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\dup_send.png"
m9 = lambda t: re.sub(r"\d", "9", t or "")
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
        print("오른쪽 버튼·메뉴", sc.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&b.innerText.trim()).map(b=>(b.id||'-')+'='+b.innerText.trim().slice(0,14)).slice(-14)"))
        sc.locator("button#SendSlip:visible").click(); sc.wait_for_timeout(1500)
        box = sc.evaluate(r"""()=>{const b=[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/^\s*(확인|취소|닫기)/.test(b.innerText));
            return b.map(x=>{let n=x;for(let i=0;i<8&&n;i++){n=n.parentElement;if(n&&n.innerText.length>40)break}return x.innerText.trim()+' :: '+(n?n.innerText:'')})}""")
        for b in box: print("첫 창:", m9(b).replace("\n", " / ")[:500])
        ok = sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$"))
        if ok.count() == 1:
            ok.first.click(); sc.wait_for_timeout(3000)
            info = sc.evaluate(r"""()=>{const ds=[...document.querySelectorAll('div')].filter(d=>d.offsetParent&&/전송취소/.test(d.innerText)&&d.innerText.length<3000);
                const d=ds.sort((a,b)=>a.innerText.length-b.innerText.length)[0]; if(!d) return null;
                return {txt:d.innerText, chk:[...d.querySelectorAll('input')].filter(i=>i.type==='checkbox'||i.type==='radio').map(i=>((i.closest('label')||i.parentElement).innerText.trim().slice(0,20))+'='+i.checked+(i.disabled?'(잠김)':''))}}""")
            sc.screenshot(path=SHOT)
            if info: print("둘째 창:", m9(info["txt"]).replace("\n", " / ")[:900]); print("체크칸", info["chk"])
            else:
                print("둘째 창 없음, 버튼", [b.strip()[:14] for b in sc.locator("button:visible").all_inner_texts() if b.strip()][-10:])
                sc.screenshot(path=SHOT)
        for name in (r"^\s*전송취소\s*$", r"^\s*취소\s*$", r"^\s*닫기\s*$"):
            b = sc.locator("button:visible", has_text=re.compile(name))
            if b.count() == 1: b.first.click(); print("닫음", name); break
        sc.wait_for_timeout(1500)
        print("닫은 뒤 상태", collections.Counter(r["st"] for r in sc.evaluate(w.CC_ROWS) or [] if r["key"] in {d["key"] for d in dup}))
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
