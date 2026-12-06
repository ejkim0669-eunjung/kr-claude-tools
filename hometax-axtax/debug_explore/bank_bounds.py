import sys, re; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
t = w.load_targets({int(sys.argv[1])})[0]; acc = int(sys.argv[2])
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa); sc = None
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[0] == "통장"][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
        w.set_start(sc, "1001")
        with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
            sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click()
        sc.wait_for_timeout(2000)
        if acc:
            with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=20000):
                sc.locator("select:visible").first.select_option(index=acc)
            sc.wait_for_timeout(2000)
        w.bank_filter(sc, "미추천")
        rs = sc.evaluate(w.BANK_ROWS, "5"); print("미추천", len(rs), [(r["i"], r["code"] != "", r["sang"]) for r in rs])
        i = rs[0]["i"]
        print(sc.evaluate(f"""()=>{{const g=Grids.getActiveGrid(); const o={{}};
          try{{g.setCurrent({{itemIndex:{i}, column:'cd_trade'}}); o.cur=JSON.stringify(g.getCurrent())}}catch(e){{o.e1=String(e)}}
          try{{o.b=JSON.stringify(g.getCellBounds({i},'cd_trade',true))}}catch(e){{o.e2=String(e)}}
          try{{o.b2=JSON.stringify(g.getCellBounds({i},'nm_sang_acctit',true))}}catch(e){{o.e3=String(e)}}
          o.top=g.getTopItem&&g.getTopItem(); o.cnt=g.getItemCount(); o.disp=g.getDisplayColumns?g.getDisplayColumns().map(c=>c.name).join(','):'';
          return o}}"""))
        if len(sys.argv) > 3:
            key = rs[0]["key"]; two = rs[0]["good2"]
            sc.evaluate(f"()=>Grids.getActiveGrid().setCurrent({{itemIndex:{i}, column:'cd_trade'}})")
            b = sc.evaluate(f"()=>Grids.getActiveGrid().getCellBounds({i},'cd_trade',true)")
            cb = sc.locator("#oneTopRight canvas").first.bounding_box()
            sc.mouse.click(cb["x"] + b["x"] + b["width"] / 2, cb["y"] + b["y"] + b["height"] / 2); sc.wait_for_timeout(400)
            sc.evaluate("()=>Grids.getActiveGrid().showEditor()"); sc.wait_for_timeout(300)
            sc.keyboard.press("Control+a"); sc.keyboard.press("Delete"); sc.keyboard.insert_text(two); sc.wait_for_timeout(300)
            sc.keyboard.press("Enter"); sc.wait_for_timeout(2500)
            print("버튼", [re.sub(r"\s+"," ",b.inner_text()) for b in sc.locator("button:visible").all() if b.inner_text().strip()][-14:])
            print("활성그리드 열", sc.evaluate("()=>{const g=Grids.getActiveGrid();return g.getColumns().filter(c=>c.visible).map(c=>c.name).slice(0,8).join(',')+' 줄'+g.getItemCount()}"))
            print("창들", [re.sub(r"\s+"," ",re.sub(r"\d","9",d.inner_text().replace(two,"[두글자]")))[:150] for d in sc.locator("div.WSC_LUXDialog:visible").all()])
            c = sc.locator("button:visible", has_text=re.compile(r"취소"))
            if c.count(): c.last.click(); sc.wait_for_timeout(800); print("취소 누름")
            sc.locator("#oneTopRight").click(position={"x": 400, "y": 60}); sc.wait_for_timeout(400)
            sc.evaluate("()=>{const g=Grids.getActiveGrid(); g.cancel&&g.cancel()}"); sc.wait_for_timeout(300)
            print("되돌린 뒤 코드칸 길이", sc.evaluate(f"()=>String(Grids.getActiveGrid().getValue({i},'cd_trade')||'').length"))
            for _ in range(1):
                print("취소 뒤", sc.evaluate(f"""()=>{{const g=Grids.getActiveGrid();const o={{edit:g.isItemEditing&&g.isItemEditing(), cnt:g.getItemCount(), cols:g.getColumns().filter(c=>c.visible).length}};
                  try{{o.b=JSON.stringify(g.getCellBounds({i},'nm_sang_acctit',true))}}catch(e){{o.e=String(e).slice(0,60)}}
                  try{{o.bo=JSON.stringify(g.getCellBounds({i},g.columnByName('nm_sang_acctit'),true))}}catch(e){{o.eo=String(e).slice(0,60)}}
                  try{{g.setCurrent({{itemIndex:{i}, column:'nm_sang_acctit'}}); o.bc=JSON.stringify(g.getCellBounds({i},'nm_sang_acctit',true))}}catch(e){{o.ec=String(e).slice(0,60)}}
                  try{{o.b1=JSON.stringify(g.getCellBounds({i},'cd_trade',true))}}catch(e){{o.e1=String(e).slice(0,60)}}
                  return o}}"""))
                sc.wait_for_timeout(1500)
    finally:
        if sc and not sc.is_closed(): sc.close()
        sa.close()
