import sys, os, re, json
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
from wehago_payroll_check_axtax import CDP
OUT = os.path.dirname(os.path.abspath(__file__))
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(CDP).contexts[0]
    sa = [x for x in c.pages if "SWSA0105" in x.url][0]
    sa.bring_to_front()
    sa.locator("button.WSC_LUXButton", has_text="사원별").first.click(); sa.wait_for_timeout(3000)
    sa.screenshot(path=os.path.join(OUT, "swsa0105_tab2.png"))
    els = sa.evaluate("""() => [...document.querySelectorAll('button:not([disabled]), span.fakeinput, input, .fakebutton')].filter(e => e.offsetParent)
        .map(e => e.tagName + '|' + (e.id||'') + '|' + (e.className||'').toString().slice(0,40) + '|' + (e.innerText||e.value||e.placeholder||'').trim().slice(0,30))""")
    open(os.path.join(OUT, "swsa0105_tab2_els.txt"), "w", encoding="utf-8").write("\n".join(els))
    got = []
    sa.on("response", lambda r: got.append(r) if "swsa0105" in r.url.lower() else None)
    sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(5000)
    sa.screenshot(path=os.path.join(OUT, "swsa0105_tab2_q.png"))
    for i, r in enumerate(got):
        print(i, r.request.method, r.url.split("?")[0][-60:], len(r.body()))
        try:
            open(os.path.join(OUT, f"resp_{i}.json"), "w", encoding="utf-8").write(json.dumps(r.json(), ensure_ascii=False, indent=1))
        except Exception as e:
            print("  json 아님")
