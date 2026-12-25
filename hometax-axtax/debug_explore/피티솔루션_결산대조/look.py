import sys; sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "SABK0103" in x.url and "피티솔루션" in x.title()][0]
    sa.screenshot(path="지금.png"); g = sa.evaluate("()=>{const g=Grids.getActiveGrid();return [g.getCurrent(),g.getDataProvider().getRowCount()<6?g.getDataProvider().getJsonRows(0,-1):null]}"); print(str(g)[:1800])
    print([t[:200] for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()])
