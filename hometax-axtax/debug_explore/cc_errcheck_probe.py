# 75번 등: 가능 줄 체크 → #SendSlip → 첫 '확인' → '자동전표 오류검증' 창 글·버튼·그리드를 읽고 찍는다.
# 전표전송·유형수정하기 안 누름. 창은 '닫기' 버튼 클릭으로 닫음(Esc 키 안 씀). 숫자 9로 가림, 상호 안 찍음.
import sys, re, collections; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, item, side = int(sys.argv[1]), sys.argv[2], sys.argv[3]
SHOT = r"C:\Users\admin\AppData\Local\Temp\claude\s\567584062600\scratchpad\errcheck.png"
def m9(t): return re.sub(r"\d", "9", t or "")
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
        rows = sc.evaluate(w.CC_ROWS) or []
        print("줄", len(rows), "상태", collections.Counter(r["st"] for r in rows))
        ok = [r for r in rows if r["st"] == "1"]
        cols = sc.evaluate("()=>Object.keys(Grids.getActiveGrid().getValues(0)||{})")
        vatk = [c for c in cols if re.search(r"vat|tax|surtax|mn_", c)]
        print("금액 열", vatk)
        for r in ok:
            v = sc.evaluate("i=>Grids.getActiveGrid().getValues(i)", r["i"])
            print(" 가능줄", r["da"][4:], "유형", r["mth"], "공제", r["gj"], "구분", r["biz"], "업종", r["cate"][:10],
                  "차변", r["chacd"], "대변", r["daecd"], {c: ("0" if not v.get(c) else f"{len(str(abs(int(float(v[c])))))}자리") for c in vatk if isinstance(v.get(c), (int, float)) or v.get(c) in (None, "")})
        if not ok:
            raise SystemExit("가능 줄 없음 — 멈춤")
        chk = sc.evaluate(w.CHECK_KEYS, [r["key"] for r in ok]); print("체크", chk)
        sc.locator("button#SendSlip:visible").click()
        print("첫 창", w.click_dialog(sc, r"^\s*확인\s*$"))
        for _ in range(16):
            sc.wait_for_timeout(500)
            if sc.get_by_text("자동전표 오류검증").count() or sc.get_by_text("분개포함").count(): break
        if not sc.get_by_text("자동전표 오류검증").count():
            print("오류검증 창이 안 뜸 — 둘째 창:", "분개포함" if sc.get_by_text("분개포함").count() else "모름")
        info = sc.evaluate(r"""()=>{const ds=[...document.querySelectorAll('div')].filter(d=>d.offsetParent&&/자동전표 오류검증/.test(d.innerText)&&d.querySelectorAll('button').length>=2);
            const d=ds.sort((a,b)=>a.innerText.length-b.innerText.length)[0]; if(!d) return null;
            return {txt:d.innerText.slice(0,3000), btn:[...d.querySelectorAll('button')].filter(b=>b.offsetParent).map(b=>(b.id||'')+'='+b.innerText.trim()),
              grids:[...d.querySelectorAll('[id]')].map(e=>e.id).filter(x=>/grid/i.test(x)).slice(0,10)}}""")
        sc.screenshot(path=SHOT)
        if info:
            print("창 글:", m9(info["txt"]).replace("\n", " / ")); print("버튼", info["btn"]); print("그리드 id", info["grids"])
        gi = sc.evaluate("""()=>{const out={keys:Object.keys(Grids).slice(0,40)};
          for(const f of ['getGrid','get','getGridById','getGridView']){ if(typeof Grids[f]==='function'){ try{const g=Grids[f]('CashBillErrorgrid'); if(g&&g.getItemCount){out.via=f; out.n=g.getItemCount();
            const v=g.getValues(0)||{}; out.fields=Object.keys(v); out.k=String(v.da_sbook)+'-'+String(v.sq_sbook); out.mth=v.ty_mth2; break}}catch(e){out['err_'+f]=String(e).slice(0,80)}}}
          const a=Grids.getActiveGrid(); out.active=a&&a.getItemCount?a.getItemCount():null; return out}""")
        av = sc.evaluate("()=>{const g=Grids.getActiveGrid();const v=g.getValues(0)||{};return {n:g.getItemCount(),f:Object.fromEntries(Object.entries(v).map(([k,x])=>[k,typeof x==='number'?'num':String(x).replace(/[0-9]/g,'9').slice(0,12)]))}}")
        print("활성 그리드 줄", av["n"], {k: v for k, v in av["f"].items() if not re.search(r"[가-힣]", v)}, "한글열", [k for k, v in av["f"].items() if re.search(r"[가-힣]", v)])
        print("그리드 접근", {k: (m9(str(v)) if k in ("k",) else v) for k, v in gi.items()})
        b = sc.locator("button:visible", has_text=re.compile(r"^\s*닫기(\(esc\))?\s*$"))
        print("닫기 버튼", b.count())
        if b.count():
            b.last.click(); sc.wait_for_timeout(1000); print("닫음")
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
