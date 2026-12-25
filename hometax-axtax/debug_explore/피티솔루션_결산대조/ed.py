import sys; sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    sa = [x for x in c.pages if "SABK0103" in x.url and "피티솔루션" in x.title()][0]
    print(sa.evaluate("()=>{const g=Grids.getActiveGrid();return [g.getDataProvider().getRowCount(), g.getCurrent().column, g.getDataProvider().getJsonRow(1).cd_trade, g.getDataProvider().getJsonRow(1).no_acct]}"))
    sa.evaluate("()=>Grids.getActiveGrid().showEditor()"); sa.wait_for_timeout(700)
    print(sa.evaluate("()=>{const e=document.activeElement;return [e.tagName,e.type, e.type!=='password'?e.value:null]}"))
    sa.evaluate("()=>Grids.getActiveGrid().cancel()"); sa.screenshot(path="지금.png", clip={"x":0,"y":230,"width":1700,"height":690})
