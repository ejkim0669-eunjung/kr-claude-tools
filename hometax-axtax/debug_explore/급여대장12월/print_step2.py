import sys, os, re
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
D = r"C:\hometax-axtax\debug_explore\급여대장12월"
DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "smarta" in x.url][0]
    print(sa.url)
    btns = sa.evaluate("""() => [...document.querySelectorAll('button')].filter(b=>{const r=b.getBoundingClientRect();return r.top<90&&r.left>1300&&r.width>0}).map(b=>[b.className.slice(0,60), b.title||'', b.innerText.trim(), Math.round(b.getBoundingClientRect().left)])""")
    print(btns)
    n0 = len(c.pages)
    pr = [b for b in sa.locator("button:visible").all() if (b.get_attribute("title") or "") in ("인쇄", "출력")]
    print("인쇄 버튼", len(pr))
    if pr:
        pr[0].click(); sa.wait_for_timeout(6000)
    print("새 탭", [x.url[:120] for x in c.pages[n0:]])
    print("창", [x.inner_text()[:300] for x in sa.locator(DLG).all()])
    sa.screenshot(path=os.path.join(D, "pr2.png"))
