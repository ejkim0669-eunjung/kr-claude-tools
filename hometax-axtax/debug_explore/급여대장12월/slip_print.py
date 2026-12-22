import sys, os, re
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
D = r"C:\hometax-axtax\debug_explore\급여대장12월"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "smarta" in x.url][0]
    print("목록 남음", sa.get_by_text("급여명세서 보내기").locator("visible=true").count())
    icons = sa.evaluate("""() => [...document.querySelectorAll('button.WSC_LUXButton')].filter(b=>{const r=b.getBoundingClientRect();return r.top<90&&r.left>1350&&r.width>0&&!b.innerText.trim()})
        .map(b=>{const r=b.getBoundingClientRect();return [Math.round(r.left),Math.round(r.top+r.height/2), (b.innerHTML.match(/(-?\\d+)px (-?\\d+)px/)||[''])[0]]})""")
    print(icons)
    pr = [i for i in icons if i[2] == "0px -505px"]
    assert len(pr) == 1, "인쇄 아이콘 하나가 아님"
    sa.mouse.click(pr[0][0] + 10, pr[0][1]); sa.wait_for_timeout(5000)
    sa.screenshot(path=os.path.join(D, "slip2.png"))
