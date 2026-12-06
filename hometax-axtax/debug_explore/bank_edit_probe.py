# 미추천 줄 Code 칸 검색창 구조 조사 — 저장 안 함, 창은 '취소' 버튼으로 닫음(Esc 금지). 이름·숫자 가림.
import sys, re; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, col, text = int(sys.argv[1]), sys.argv[2], sys.argv[3]
t = w.load_targets({row})[0]
M = lambda s: re.sub(r"[가-힣A-Za-z]", "가", re.sub(r"\d", "9", str(s)))
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa); sc = None
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[0] == "통장"][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
        sc.locator("button.btn_filter:visible", has_text=re.compile(r"^\s*미추천")).first.click(); sc.wait_for_timeout(2500)
        sc.locator("#oneTopRight").click(position={"x": 400, "y": 60}); sc.wait_for_timeout(400)
        io = sys.argv[4] if len(sys.argv) > 4 else ""
        i = sc.evaluate("io=>{const g=Grids.getActiveGrid();for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);const d=Number(v.deposit_amount)>0?'입금':Number(v.withdraw_amount)>0?'출금':'';if(String(v.ty_jungstat)==='5'&&(!io||d===io))return i}return -1}", io)
        print("미추천 첫 줄", i)
        sc.evaluate(f"()=>{{const g=Grids.getActiveGrid(); g.setCurrent({{itemIndex:{i}, column:'{col}'}}); g.setFocus&&g.setFocus()}}")
        sc.wait_for_timeout(500)
        b = sc.evaluate(f"()=>Grids.getActiveGrid().getCellBounds({i},'{col}',true)")
        cb = sc.locator("#oneTopRight canvas").first.bounding_box()
        sc.mouse.click(cb["x"] + b["x"] + b["width"] / 2, cb["y"] + b["y"] + b["height"] / 2); sc.wait_for_timeout(500)
        print("클릭 뒤 현재", sc.evaluate("()=>JSON.stringify(Grids.getActiveGrid().getCurrent())"))
        sc.evaluate("()=>Grids.getActiveGrid().showEditor()"); sc.wait_for_timeout(400)
        if text == "@적요":
            text = sc.evaluate(f"()=>String(Grids.getActiveGrid().getValue({i},'nm_good')||'').trim().slice(0,2)")
        H = lambda x: str(x).replace(text, "[두글자]")
        sc.keyboard.press("Control+a"); sc.keyboard.press("Delete")
        sc.keyboard.insert_text(text); sc.wait_for_timeout(500)
        print("편집중", sc.evaluate("()=>{const a=document.activeElement;return a?(a.tagName+' len='+(a.value||'').length+' cls='+a.className):''}"),
              "editing", sc.evaluate("()=>JSON.stringify(Grids.getActiveGrid().isItemEditing())"), "editval len", sc.evaluate("()=>String(Grids.getActiveGrid().getEditValue&&Grids.getActiveGrid().getEditValue()||'').length"))
        sc.keyboard.press("Enter"); sc.wait_for_timeout(2500)
        print("취소 글자 버튼", sc.locator("button:visible", has_text="취소").count(), "확인", sc.locator("button:visible", has_text="확인").count())
        for d in sc.locator("div.WSC_LUXDialog:visible, [class*=Dialog]:visible, [class*=popup]:visible, [class*=layer]:visible, [class*=Pop]:visible").all():
            tx = d.inner_text().strip()
            if tx: print("창:", M(tx.replace("\n", " / "))[:400])
        dlg = sc.locator("button:visible", has_text="확인(enter)")
        if dlg.count():
            box = dlg.first.evaluate_handle("e=>{let n=e;for(let i=0;i<10&&n;i++){n=n.parentElement;if(n&&n.querySelector('canvas,table'))break}return n}")
            print("창 글씨:", re.sub(r"\s+", " ", box.evaluate("n=>n.innerText"))[:400])
            print("창 안 그리드:", box.evaluate("n=>[...n.querySelectorAll('canvas')].length"), "table", box.evaluate("n=>[...n.querySelectorAll('tr')].length"))
            print("활성그리드 줄", sc.evaluate("()=>{const g=Grids.getActiveGrid();const r=[];for(let i=0;i<Math.min(g.getItemCount(),8);i++){const v=g.getValues(i);r.push(Object.entries(v).filter(([k,x])=>x!==''&&x!=null&&!/amount|abstract|consignee|nm_good|nm_trade|stand|no_biz/.test(k)).map(([k,x])=>k+'='+String(x).slice(0,12)).join(','))}return [g.getItemCount(), r]}"))
        print("버튼", [b.inner_text().strip() for b in sc.locator("button:visible").all() if b.inner_text().strip()][-12:])
        print("현재칸 값", M(sc.evaluate(f"()=>Grids.getActiveGrid().getValue({i},'{col}')")), "상대계정", sc.evaluate(f"()=>String(Grids.getActiveGrid().getValue({i},'nm_sang_acctit'))+' '+String(Grids.getActiveGrid().getValue({i},'cd_sang_acctit'))+' 상태'+Grids.getActiveGrid().getValue({i},'ty_jungstat')"))
    finally:
        if sc and not sc.is_closed():
            c = sc.locator("button:visible", has_text=re.compile(r"취소"))
            print("취소버튼", c.count())
            if c.count(): c.last.click(); sc.wait_for_timeout(800)
            sc.close()
        sa.close()
