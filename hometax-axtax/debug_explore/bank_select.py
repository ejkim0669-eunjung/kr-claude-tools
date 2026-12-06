import sys, re; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
t = w.load_targets({int(sys.argv[1])})[0]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa); sc = None
    try:
        el = sa.locator("a.data_svc_card")
        k = [k for k, s in enumerate(el.all_inner_texts()) if w.parse_card(s)[0] == "통장"][0]
        with ctx.expect_page(timeout=20000) as np: el.nth(k).click()
        sc = np.value; sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(6000)
        s = sc.locator("select:visible").first
        print(s.evaluate("s=>({n:s.options.length, dis:s.disabled, idx:s.selectedIndex, optdis:[...s.options].map(o=>o.disabled), vals:[...s.options].map(o=>o.value===''?'빈값':'값'+o.value.length)})"))
        sc.set_default_timeout(5000)
        for oi in range(1, 20):
            try:
                with sc.expect_response(lambda r: "saac0107/tab1/top/search/select" in r.url, timeout=15000):
                    s.select_option(index=oi)
                sc.wait_for_timeout(2000)
                print(oi, "됨", s.evaluate("s=>s.options.length+' idx'+s.selectedIndex+' dis'+s.disabled"))
            except Exception as e:
                print(oi, "실패:", str(e).splitlines()[0][:120], s.evaluate("s=>s.options.length+' idx'+s.selectedIndex+' dis'+s.disabled+' vis'+(s.offsetParent!==null)"))
                print("  ", [l.strip()[:100] for l in str(e).splitlines()[1:8]])
                print("  창", [re.sub(r"\d","9",d.inner_text())[:80] for d in sc.locator("div.WSC_LUXDialog").all() if d.is_visible()])
                break
    finally:
        if sc and not sc.is_closed(): sc.close()
        sa.close()
