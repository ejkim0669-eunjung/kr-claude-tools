import sys, re; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
t = w.load_targets({16})[0]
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
        print(sc.evaluate("""()=>{const g=Grids.getActiveGrid(); const ks=[];
          for(const k in g){ if(typeof g[k]==='function' && /bound|cell|edit|current|commit|focus|column|layout|rect|index/i.test(k)) ks.push(k)} return ks.sort().join(' ')}"""))
        print(sc.evaluate("()=>{const g=Grids.getActiveGrid(); try{return JSON.stringify(g.getCellBounds(1,'cd_trade',true))}catch(e){return 'err '+e}}"))
        print(sc.evaluate("()=>{const g=Grids.getActiveGrid(); const c=g.columnByName('cd_trade'); return JSON.stringify({ed:c.editor, btn:c.button, ro:c.readOnly, edit:c.editable, lk:c.lookupDisplay})}"))
        print(sc.evaluate("()=>{const g=Grids.getActiveGrid(); const c=g.columnByName('nm_sang_acctit'); return JSON.stringify({ed:c.editor, btn:c.button, ro:c.readOnly, edit:c.editable})}"))
        print(sc.evaluate("()=>{const g=Grids.getActiveGrid(); return JSON.stringify(g.getEditOptions&&g.getEditOptions())}"))
        print("canvas", sc.locator("#oneTopRight canvas").first.bounding_box())
    finally:
        if sc and not sc.is_closed(): sc.close()
        sa.close()
