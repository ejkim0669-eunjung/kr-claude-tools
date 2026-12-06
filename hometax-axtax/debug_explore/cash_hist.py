# 현금영수증 이전 확정 전표 읽기 시험 (조회만). 이름·금액 안 찍음.
import sys, re, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, side, mmdd = int(sys.argv[1]), sys.argv[2], sys.argv[3]
t = w.load_targets({row})[0]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa); sc = None
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[:2] == (sys.argv[4] if len(sys.argv) > 4 else "현금영수증", side)][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
        w.set_start(sc, mmdd)
        with sc.expect_response(lambda r: re.search(r"saac010[56]/[5689]/?$", r.url.split("?")[0]) is not None, timeout=20000) as rr:
            sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click()
        sc.wait_for_timeout(2500)
        sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        rows = sc.evaluate("""()=>{const g=Grids.getActiveGrid();const r=[];for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);
          r.push({st:String(v.ty_jungstat), gj:String(v.ty_gongjea), mth:String(v.ty_mth2), cha:String(v.nm_acctit_cha), dae:String(v.nm_acctit_dae), tr:String(v.nm_trade||''), biz:String(v.ty_biz), cate:String(v.bizcate||''), code:String(v.cd_trade||'').trim()!==''})}return r}""")
        print("열 속성", sc.evaluate("""()=>{const g=Grids.getActiveGrid();return ['ty_gongjea','ty_mth2','ty_biz','nm_acctit_cha','gj_gubun'].map(n=>{const c=g.columnByName(n);if(!c)return n+':없음';
          return n+' hdr='+(c.header&&c.header.text)+' vals='+JSON.stringify(c.values||'')+' labels='+JSON.stringify(c.labels||'')+' lk='+c.lookupDisplay+' ed='+JSON.stringify(c.editor||'')+' btn='+c.button+' ro='+c.readOnly+' edit='+c.editable})}"""))
        print("표시값", sc.evaluate("""()=>{const g=Grids.getActiveGrid();const o={};const c=g.columnByName('ty_biz');
          o.fns=Object.keys(g).filter(k=>/display/i.test(k)&&typeof g[k]==='function').join(' ');
          o.col=JSON.stringify(c,(k,v)=>typeof v==='function'?'fn':v).slice(0,600);
          const seen={};for(let i=0;i<g.getItemCount();i++){const b=String(g.getValue(i,'ty_biz'));if(seen[b])continue;
            try{seen[b]=JSON.stringify(g.getDisplayValues?g.getDisplayValues(i):null).match(/ty_biz[^,]*/)?.[0]||'?'}catch(e){seen[b]='err '+e}}
          o.seen=seen;return o}"""))
        print("줄", len(rows), "상태", collections.Counter(r["st"] for r in rows))
        print("국세청(ty_gongjea)", collections.Counter((r["st"], r["gj"]) for r in rows))
        print("유형(ty_mth2)", collections.Counter((r["st"], r["mth"]) for r in rows))
        print("구분(ty_biz)", collections.Counter((r["biz"], r["mth"]) for r in rows))
        print("차변", collections.Counter((r["st"], r["cha"]) for r in rows).most_common(12))
        done = {r["tr"] for r in rows if r["st"] == "2"}
        todo = [r for r in rows if r["st"] in ("1", "5")]
        print("미전송", len(todo), "그중 같은 거래처 확정 이력 있음", sum(1 for r in todo if r["tr"] in done))
        for mth in sorted({r["mth"] for r in rows}):
            i = [j for j, r in enumerate(rows) if r["mth"] == mth][0]
            b = sc.evaluate(f"()=>{{const g=Grids.getActiveGrid(); g.setCurrent({{itemIndex:{i},column:'nm_remark'}}); return g.getCellBounds({i},'nm_remark',true)}}")
            cb = sc.locator("#GRID_TOP canvas").first.bounding_box()
            sc.mouse.click(cb["x"] + b["x"] + 5, cb["y"] + b["y"] + b["height"] / 2); sc.wait_for_timeout(1500)
            sc.locator("#GRID_BOTTOM").click(position={"x": 5, "y": 5}); sc.wait_for_timeout(300)
            print("유형", mth, "상태", rows[i]["st"], "아래분개", sc.evaluate("()=>{const g=Grids.getActiveGrid();const r=[];for(let i=0;i<g.getItemCount();i++)r.push(String(g.getValue(i,'nm_acctit')));return r.join(',')}"))
            sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(300)
        res = rr.value.json(); d = res.get("data") if isinstance(res, dict) else res
        d = d if isinstance(d, list) else (d.get("result1") or d.get("list") or []) if isinstance(d, dict) else []
        if isinstance(res, dict) and not d: print("data 구조", type(res.get("data")).__name__, list(res.get("data").keys())[:10] if isinstance(res.get("data"), dict) else "")
        if d:
            print("응답 줄 키", " ".join(sorted(d[0].keys())))
            print("  구분x공제", collections.Counter((str(x.get("ty_biz")), str(x.get("ty_gongjea")), str(x.get("freetax")), str(x.get("bizcate"))[:8]) for x in d).most_common(14))
            for kk in sorted(d[0].keys()):
                if re.search(r"biz|ty_|gong|mth|jong|cate|cond|type|gubun", kk, re.I):
                    print("  ", kk, collections.Counter(str(x.get(kk))[:12] for x in d).most_common(6))
    finally:
        if sc and not sc.is_closed(): sc.close()
        sa.close()
