import sys
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as pw:
    br=pw.chromium.connect_over_cdp("http://127.0.0.1:9333")
    pg=next(p for c in br.contexts for p in c.pages if "hometax.go.kr" in p.url)
    r=pg.evaluate("""()=>[...document.querySelectorAll('a')].filter(e=>/발급|세금계산서/.test(e.textContent)&&e.textContent.trim().length<45).map(e=>[e.id,e.textContent.trim().replace(/\\s+/g,' '),!!e.offsetParent])""")
    for x in r: print(x)
