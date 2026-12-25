import sys
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
mid=sys.argv[1]
with sync_playwright() as pw:
    br=pw.chromium.connect_over_cdp("http://127.0.0.1:9333")
    pg=next(p for c in br.contexts for p in c.pages if "hometax.go.kr" in p.url)
    if mid!="-":
        pg.evaluate("id=>document.getElementById(id).click()",mid); pg.wait_for_timeout(7000)
    print(pg.url)
    for fr in pg.frames:
        t=fr.evaluate("document.body?document.body.innerText:''")
        i=t.find("서브메뉴"); print("FRAME",fr.url[:120],len(t)); print(t[max(i,0):max(i,0)+2500].replace("\n"," | "))
        r=fr.evaluate("""()=>[...document.querySelectorAll('input,select,button,a.w2anchor2,iframe')].filter(e=>e.offsetParent&&!/wfHeader|Footer/.test(e.id)&&e.type!='password').map(e=>[e.tagName,e.type||'',e.id,(e.tagName=='SELECT'?e.selectedOptions[0]?.text:(e.type=='button'||e.type=='submit')?e.value:(e.type=='radio'||e.type=='checkbox')?String(e.checked):e.value?'입력됨':'')||'',(e.title||e.innerText||'').trim().slice(0,40)])""")
        for x in r[:90]: print(x)
