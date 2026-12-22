import sys, os, re
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
D = r"C:\hometax-axtax\debug_explore\급여대장12월"
DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "smarta" in x.url][0]
    icons = sa.evaluate("""() => [...document.querySelectorAll('button.WSC_LUXButton')].filter(b=>{const r=b.getBoundingClientRect();return r.top<90&&r.left>1500&&r.width>0&&!b.innerText.trim()})
        .map(b=>{const r=b.getBoundingClientRect();return [Math.round(r.left),Math.round(r.top+r.height/2), b.innerHTML.replace(/\\s+/g,' ').slice(0,200)]})""")
    for i in icons: print(i)
    x, y = icons[0][0] + 10, icons[0][1]
    n0 = len(c.pages)
    sa.mouse.click(x, y); sa.wait_for_timeout(6000)
    print("새 탭", [q.url[:120] for q in c.pages[n0:]])
    print("창", [q.inner_text()[:300] for q in sa.locator(DLG).all()])
    sa.screenshot(path=os.path.join(D, "pr3.png"))
