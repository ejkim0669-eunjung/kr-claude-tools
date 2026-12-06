# 카드·현금 계획 보기 + (인자 edit 주면) 첫 고칠 칸 하나만 실제로 넣어 보기. 이름·금액 안 찍음.
import sys, re, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, item, side = int(sys.argv[1]), sys.argv[2], sys.argv[3]
do = sys.argv[4] if len(sys.argv) > 4 else ""
t = w.load_targets({row})[0]
since = f"2026{w.START_MONTH[t[1]]:02d}01"
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa); sc = None
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[:2] == (item, side)][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
        sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click(); sc.wait_for_timeout(4000)
        sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        rows = sc.evaluate(w.CC_ROWS)
        todo, edits = w.plan_cardcash(rows, item, side, since)
        print("전체", len(rows), "대상", len(todo), "고칠칸", collections.Counter((c, v) for _, c, v in edits))
        print("화면 순서", sc.evaluate("()=>{const g=Grids.getActiveGrid();return g.getColumns().filter(c=>c.visible).sort((a,b)=>a.displayIndex-b.displayIndex).map(c=>c.name+'='+(c.header&&c.header.text)+(c.readOnly||c.editable===false?'(읽기)':'')).join(' | ')}"))
        rmap = {r["key"]: r for r in rows}
        print("국세청불공제→공제", sum(1 for k2, c, v in edits if c == "ty_mth2" and v != "3" and rmap[k2]["gj"] != "1"),
              "35만이상 공제", sum(1 for k2, c, v in edits if c == "ty_mth2" and v != "3" and rmap[k2]["total"] >= 350000))
        if side == "매출":
            done = [r for r in rows if r["st"] == "2"]; todo2 = [r for r in rows if r["st"] in ("1","5")]
            print("확정", len(done), "기준후보", collections.Counter((bool(r["code"]), len(r["remark"]), r["chacd"], r["daecd"]) for r in done).most_common(3))
            print("대상", collections.Counter((bool(r["code"]), len(r["remark"]), r["chacd"], r["daecd"]) for r in todo2).most_common(3))
            print("품명 같음?", len({r["remark"] for r in done} & {r["remark"] for r in todo2}))
        print("구분글씨", collections.Counter(r["biz"] for r in rows))
        if do == "pos" and edits:
            key = edits[0][0]; i = [r["i"] for r in rows if r["key"] == key][0]
            print("i", i, "canvas들", [c.bounding_box() for c in sc.locator("#GRID_TOP canvas").all()], "grid div", sc.locator("#GRID_TOP").bounding_box())
            print("스크롤 함수", sc.evaluate("()=>{const g=Grids.getActiveGrid();const ks=[];for(const k in g){if(typeof g[k]==='function'&&/top|scroll|visible|ensure/i.test(k))ks.push(k)}return ks.join(' ')}"))
            print(sc.evaluate(f"""()=>{{const g=Grids.getActiveGrid(); g.setTopItem&&g.setTopItem({i}); g.setCurrent({{itemIndex:{i},column:'ty_mth2'}});
              return {{cur:g.getCurrent(), b:g.getCellBounds({i},'ty_mth2',true), top:g.getTopItem&&g.getTopItem(), cnt:g.getItemCount()}}}}"""))
            sc.wait_for_timeout(800)
            print("기다린 뒤", sc.evaluate(f"()=>{{const g=Grids.getActiveGrid(); return [g.getCellBounds({i},'ty_mth2',true), g.getCellBounds({i},'nm_acctit_cha',true), g.getCellBounds({i},'nm_trade',true)]}}"))
            b = sc.evaluate(f"()=>Grids.getActiveGrid().getCellBounds({i},'ty_mth2',true)")
            cb = sc.locator("#GRID_TOP canvas").first.bounding_box()
            print("mouseToIndex", sc.evaluate(f"""()=>{{const g=Grids.getActiveGrid(); const out=[];
               for(let y=10;y<356;y+=14){{ for(let x=0;x<1272;x+=20){{ let r; try{{r=g.mouseToIndex(x,y)}}catch(e){{return 'err '+e}}
                 if(r&&r.itemIndex==={i}&&(r.column&&(r.column.name||r.column)==='ty_mth2'||r.fieldName==='ty_mth2')){{out.push([x,y]);break}} }} }}
               let s; try{{s=JSON.stringify(g.mouseToIndex(1000,100),(k,v)=>k==='column'&&v&&v.name?v.name:v)}}catch(e){{s='err '+e}}
               return {{hits:out.slice(0,3), sample:s}}}}"""))
            print("클릭 전 top", sc.evaluate("()=>Grids.getActiveGrid().getTopItem()"))
            sc.mouse.click(cb["x"] + b["x"] + b["width"] / 2, cb["y"] + b["y"] + b["height"] / 2); sc.wait_for_timeout(600)
            print("클릭 뒤", sc.evaluate("()=>{const g=Grids.getActiveGrid();return [g.getCurrent(), g.getTopItem()]}"), "같은 그리드?", sc.evaluate("()=>Grids.getActiveGrid().getItemCount()"))
            do = ""
        if do == "mth2" and edits:
            key = [e for e in edits if e[1] == "ty_mth2"][0][0]; r0 = [r for r in rows if r["key"] == key][0]; i = r0["i"]
            reqs = []
            sc.on("request", lambda q: q.method != "GET" and "smarta/saac" in q.url and reqs.append(q.url.split("?")[0][-50:]))
            sc.evaluate(f"()=>Grids.getActiveGrid().setCurrent({{itemIndex:{i},column:'ty_mth2'}})"); sc.wait_for_timeout(600)
            b = sc.evaluate(f"""()=>{{const g=Grids.getActiveGrid(); const hit=[]; for(let y=4;y<600;y+=6){{for(let x=2;x<1300;x+=8){{const r=g.mouseToIndex(x,y); if(r&&r.itemIndex==={i}&&r.fieldName==='ty_mth2')hit.push([x,y])}}}} const xs=hit.map(h=>h[0]),ys=hit.map(h=>h[1]); return {{x:(Math.min(...xs)+Math.max(...xs))/2,y:(Math.min(...ys)+Math.max(...ys))/2}}}}""")
            cb = sc.locator("#GRID_TOP canvas").first.bounding_box()
            sc.mouse.dblclick(cb["x"] + b["x"], cb["y"] + b["y"]); sc.wait_for_timeout(800)
            st = lambda: sc.evaluate("()=>{const g=Grids.getActiveGrid();const a=document.activeElement;return {editing:g.isItemEditing(), cur:g.getCurrent().fieldName, ev:String(g.getEditValue&&g.getEditValue()), ae:a.tagName+'/'+(a.value||'')+'/'+(a.className||'').toString().slice(0,30)}}")
            print("더블클릭 뒤", st(), "창", [w.mask(d.inner_text())[:150] for d in sc.locator("div.WSC_LUXDialog, [class*=ropdown], [class*=list_layer]").all() if d.is_visible() and d.inner_text().strip()][:3])
            sc.keyboard.press("Control+a"); sc.keyboard.insert_text("3"); sc.wait_for_timeout(500)
            print("넣은 뒤", st())
            sc.keyboard.press("Tab"); sc.wait_for_timeout(2000)
            print("Tab 뒤", st(), "요청", reqs, "값", sc.evaluate(f"()=>String(Grids.getActiveGrid().getValue({i},'ty_mth2'))"))
            do = ""
        if do == "mth" and edits:
            key = [e for e in edits if e[1] == "ty_mth2"][0][0]; r0 = [r for r in rows if r["key"] == key][0]
            print("대상 줄 구분", r0["biz"], "유형", r0["mth"], "국세청공제", sc.evaluate(f"()=>{{const g=Grids.getActiveGrid();return String(g.getValue({r0['i']},'ty_gongjea'))+' freetax '+String(g.getValue({r0['i']},'freetax'))}}"))
            c = sc.evaluate("()=>{const c=Grids.getActiveGrid().columnByName('ty_mth2');return JSON.stringify({ro:c.readOnly,ed:c.editable,editor:c.editor,dyn:!!c.dynamicStyles,styles:c.styles&&c.styles.editable})}")
            print("유형 열", c)
            orig = w.bank_cell.__code__
            sc.evaluate(f"()=>{{const g=Grids.getActiveGrid(); g.setCurrent({{itemIndex:{r0['i']},column:'ty_mth2'}})}}"); sc.wait_for_timeout(600)
            print("편집가능?", sc.evaluate(f"()=>{{const g=Grids.getActiveGrid(); g.showEditor(); return [g.isItemEditing&&g.isItemEditing(), document.activeElement.tagName, (document.activeElement.value||'').length]}}"))
            do = ""
        if do and edits:
            key, col, val = edits[0]
            if do == "mthone":
                key = [e for e in edits if e[1] == "ty_mth2"][0][0]
                edits = [e for e in edits if e[0] == key and e[1] == "ty_mth2"]
            elif do != "all": edits = [e for e in edits if e[0] == key]
            reqs = []
            sc.on("request", lambda q: q.method != "GET" and "wehago" in q.url and reqs.append(q.method + " " + q.url.split("?")[0][-60:]))
            sc.on("response", lambda q: q.request.method != "GET" and "smarta/saac" in q.url and reqs.append(f"  응답{q.status}"))
            for key, col, val in edits:
                ok = w.bank_cell(sc, key, col, val, grid="GRID_TOP")
                sc.wait_for_timeout(1000)
                dl = [w.mask(d.inner_text())[:120] for d in sc.locator("div.WSC_LUXDialog").all() if d.is_visible() and d.inner_text().strip()]
                r = [x for x in sc.evaluate(w.CC_ROWS) if x["key"] == key]
                if col == "ty_mth2":
                    print("커밋 전 값", sc.evaluate(f"()=>{{const g=Grids.getActiveGrid();return [g.isItemEditing(), String(g.getEditValue&&g.getEditValue())]}}"))
                    sc.evaluate("()=>{const g=Grids.getActiveGrid(); try{g.commit(true)}catch(e){return String(e)}}"); sc.wait_for_timeout(2500)
                    for d in sc.locator("div.WSC_LUXDialog").all():
                        if d.is_visible() and d.inner_text().strip(): print("커밋 뒤 창", w.mask(d.inner_text())[:200])
                print("요청들", reqs[-8:]); reqs.clear()
                print("넣기", col, val, "결과", ok, "창", dl, "지금", r and {k2: r[0][k2] for k2 in ("st", "mth", "chacd", "cha")})
    finally:
        if sc and not sc.is_closed(): sc.close()
        sa.close()
