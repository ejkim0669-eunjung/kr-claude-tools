import sys, os, re
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
D = r"C:\hometax-axtax\debug_explore\급여대장12월"
DLG = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "SWSA0101" in x.url][0]
    dl = sa.locator(DLG).filter(has_text="전월데이터를 복사하시겠습니까")
    assert dl.count() == 1
    dl.locator("button:visible", has_text="예(enter)").click(); sa.wait_for_timeout(2500)
    sa.screenshot(path=os.path.join(D, "c4_yes.png"))
    print("창:", [x.inner_text().strip()[:80] for x in sa.locator(DLG).all()])
    print("fakeinput:", sa.locator("span.fakeinput:visible").all_inner_texts()[:4])
    print("focus:", sa.evaluate("(()=>{const e=document.activeElement;return e.tagName+' '+e.className+' '+(e.value||'')})()"))
