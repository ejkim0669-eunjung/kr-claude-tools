# 현금영수증 일괄변경 확인창만 읽고 취소. 이름·금액 안 찍음.
import sys, re; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
row, side, col = int(sys.argv[1]), sys.argv[2], sys.argv[3]
t = w.load_targets({row})[0]
M = lambda s: re.sub(r"\d", "9", re.sub(r"\s+", " ", str(s)))
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa); sc = None
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[:2] == ("현금영수증", side)][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
        w.set_start(sc, {"법인": "1001", "개인": "0701"}[t[1]])
        sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click(); sc.wait_for_timeout(4000)
        sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        print("열별 서로 다른 값 수", sc.evaluate("""()=>{const g=Grids.getActiveGrid();const o={};
          for(const c of ['cd_trade','nm_remark','nm_acctit_cha','nm_acctit_dae','ty_jungstat']){const s=new Set();for(let i=0;i<g.getItemCount();i++)s.add(String(g.getValue(i,c)));o[c]=s.size}
          o.n=g.getItemCount(); o.st=[...new Set([...Array(g.getItemCount()).keys()].map(i=>String(g.getValue(i,'ty_jungstat'))))].join(',');
          o.chk=g.getCheckedRows?g.getCheckedRows().length:-1; return o}"""))
        print("계정 값", sc.evaluate("""()=>{const g=Grids.getActiveGrid();const o={};for(const c of ['nm_acctit_cha','nm_acctit_dae']){const s={};for(let i=0;i<g.getItemCount();i++){const v=String(g.getValue(i,c));s[v]=(s[v]||0)+1}o[c]=s}return o}"""))
        sc.evaluate("()=>Grids.getActiveGrid().checkAll(true)"); sc.wait_for_timeout(500)
        b = sc.evaluate(f"()=>{{const g=Grids.getActiveGrid(); g.setCurrent({{itemIndex:0,column:'{col}'}}); return g.getCellBounds(0,'{col}',true)}}")
        cb = sc.locator("#GRID_TOP canvas").first.bounding_box()
        sc.mouse.click(cb["x"] + b["x"] + b["width"] / 2, cb["y"] + b["y"] + b["height"] / 2); sc.wait_for_timeout(600)
        print("일괄변경 버튼", sc.locator("button#AllChange:visible").count(), "체크", sc.evaluate("()=>Grids.getActiveGrid().getCheckedRows().length"))
        if sc.locator("button#AllChange:visible").count():
            sc.locator("button#AllChange:visible").click(); sc.wait_for_timeout(1500)
            for d in sc.locator("div.WSC_LUXDialog").all():
                if d.is_visible() and d.inner_text().strip(): print("창:", M(d.inner_text())[:300])
            print("버튼", [M(x.inner_text()) for x in sc.locator("button:visible").all() if re.search("확인|취소", x.inner_text())])
            c = sc.locator("button:visible", has_text=re.compile(r"^\s*취소"))
            if c.count(): c.first.click(); print("취소 누름")
    finally:
        if sc and not sc.is_closed(): sc.close()
        sa.close()
