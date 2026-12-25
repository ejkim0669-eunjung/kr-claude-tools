import sys
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
with sync_playwright() as pw:
    br=pw.chromium.connect_over_cdp("http://127.0.0.1:9333")
    pg=next(p for c in br.contexts for p in c.pages if "hometax.go.kr" in p.url)
    pg.on("dialog",lambda d:(print("DIALOG",d.message),d.dismiss()))
    n=len(pg.context.pages)
    pg.evaluate("document.getElementById('mf_txppWframe_trigger501').click()"); pg.wait_for_timeout(5000)
    for p in pg.context.pages[n:]: print("새창",p.url)
    r=pg.evaluate("""()=>[...document.querySelectorAll('.w2window,[class*=w2popup],[role=dialog]')].filter(e=>e.offsetParent||getComputedStyle(e).position=='fixed'&&getComputedStyle(e).display!='none').map(e=>[e.id,e.innerText.slice(0,1500),[...e.querySelectorAll('input,select,button,a')].filter(x=>x.offsetParent&&x.type!='password').map(x=>[x.tagName,x.type||'',x.id,['button','submit'].includes(x.type)?x.value:'',(x.title||x.innerText||'').trim().slice(0,40),x.checked])])""")
    for i,t,b in r:
        print("POP",i,t.replace("\n"," | "))
        for x in b[:50]: print("  ",x)
