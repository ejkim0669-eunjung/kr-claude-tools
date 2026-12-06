import sys, re; sys.path.insert(0, r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as w
from playwright.sync_api import sync_playwright
t = w.load_targets({int(sys.argv[1])})[0]
with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(w.CDP).contexts[0]
    m = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")][0]
    sa = w.open_smarta(ctx, m, t[3], t[2]); w.survey(sa)
    orig = w.bank_filter
    def bf(sc, name):
        sc.set_default_timeout(8000)
        orig(sc, name)
        print("필터", name, "후 select 상태", sc.locator("select:visible").count(), sc.locator("select:visible").first.evaluate("s=>s.disabled+' idx'+s.selectedIndex+' n'+s.options.length+' 앞'+[...s.options].slice(0,2).map(o=>o.value).join(',')"))
    w.bank_filter = bf
    try:
        print(w.send_bank(ctx, sa, "1001", False))
    except Exception as e:
        print("실패", str(e).splitlines()[0][:150]); print([l.strip()[:110] for l in str(e).splitlines()[1:10]])
    finally:
        for x in ctx.pages:
            if "smarta" in x.url: x.close()
