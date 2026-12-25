import sys,re,os,json,collections
sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from playwright.sync_api import sync_playwright
S=os.path.dirname(os.path.abspath(__file__)); P="mf_txppWframe_"
with sync_playwright() as pw:
    br=pw.chromium.connect_over_cdp("http://127.0.0.1:9333")
    pg=next(p for x in br.contexts for p in x.pages if "hometax.go.kr" in p.url)
    pg.on("dialog",lambda q:(print("DIALOG",q.type,q.message),q.accept()))
    if "up" in sys.argv:
        pg.set_input_files("#"+P+"filename",r"C:\Users\admin\Desktop\1. 김은정 거래처\세금계산서 양식-수정.xls")
        pg.wait_for_timeout(1500)
        pg.evaluate("i=>document.getElementById(i).click()",P+"trigger37"); pg.wait_for_timeout(9000)
    print("팝업",pg.evaluate("()=>[...document.querySelectorAll('.w2window,[class*=w2popup],[class*=messagebox]')].filter(e=>getComputedStyle(e).display!='none'&&e.getClientRects().length).map(e=>[e.id,e.innerText.slice(0,500),[...e.querySelectorAll('input[type=button],button,a')].map(b=>[b.id,b.value||b.innerText])])"))
    t=pg.evaluate("document.body.innerText"); print(re.findall(r"총 건수 : *[\d,]+",t),re.findall(r"\[ 현재.*?\]",t))
    # 그리드 자료
    g=pg.evaluate("""()=>{const o=[];const w=window.WebSquare||{};for(const e of document.querySelectorAll('#mf_txppWframe [id]')){let c=null;try{c=window.$p&&$p.getComponentById(e.id)}catch(x){};if(c&&c.getRowCount&&c.getAllJSON){o.push([e.id,c.getRowCount(),c.getAllJSON()])}}return o}""")
    print("그리드",[(x[0],x[1]) for x in g])
    for x in g:
        if x[1]: json.dump(x[2],open(os.path.join(S,"grid.json"),"w",encoding="utf-8"),ensure_ascii=False); print({k:re.sub(r"\d","9",re.sub(r"[가-힣]","가",str(v)))[:25] for k,v in x[2][0].items()})
    rs=pg.evaluate("()=>[...document.querySelectorAll('#mf_txppWframe tbody tr')].filter(e=>e.getClientRects().length).map(e=>[...e.cells].map(c=>c.innerText.trim())).filter(c=>c.length>10)")
    print("DOM줄",len(rs)); json.dump(rs,open(os.path.join(S,"dom.json"),"w",encoding="utf-8"),ensure_ascii=False)
