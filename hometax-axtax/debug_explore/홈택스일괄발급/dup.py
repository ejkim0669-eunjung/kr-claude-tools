import sys,re,os,collections
sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from playwright.sync_api import sync_playwright
S=os.path.dirname(os.path.abspath(__file__))
a=openpyxl.load_workbook(os.path.join(S,"form.xlsx"),data_only=True).worksheets[0]
F=collections.Counter((re.sub(r"\D","",str(a[f"K{r}"].value)).zfill(10),int(a[f"T{r}"].value)) for r in range(7,51))
P="mf_txppWframe_"
with sync_playwright() as pw:
    br=pw.chromium.connect_over_cdp("http://127.0.0.1:9333")
    pg=next(p for x in br.contexts for p in x.pages if "hometax.go.kr" in p.url)
    pg.on("dialog",lambda q:(print("DIALOG",q.message),q.accept()))
    clk=lambda i,w=5000:(pg.evaluate("i=>document.getElementById(i).click()",P+i),pg.wait_for_timeout(w))
    T=lambda:pg.evaluate("document.body.innerText")
    clk("btnChk1",1500)
    print([pg.evaluate("i=>document.getElementById(i).value",P+i) for i in("inqrDtStrt_input","inqrDtEnd_input")])
    pg.select_option("#"+P+"selectbox90",label="50")
    clk("trigger50",7000); clk("btnDownload3",7000)
    if "현재 조회되는 사업자는" in T(): sys.exit("수임처 상태 - 중단")
    pops=pg.evaluate("()=>[...document.querySelectorAll('.w2window,[class*=w2popup]')].filter(e=>getComputedStyle(e).display!='none'&&e.getClientRects().length).map(e=>e.innerText.slice(0,200))"); print("팝업",pops)
    tot=re.search(r"총\s*([\d,]+)\s*건",T()); tot=int(tot[1].replace(",","")); print("총",tot)
    rows=[]; seen=set()
    for n in range(1,(tot+49)//50+1):
        rs=pg.evaluate("""()=>[...document.querySelectorAll('#mf_txppWframe tbody tr')].filter(e=>e.getClientRects().length).map(e=>[...e.cells].map(c=>c.innerText.trim())).filter(c=>c.length>10&&c.some(x=>/^20\\d\\d-?\\d\\d-?\\d\\d$/.test(x)))""")
        if n==1 and rs: print("칸수",len(rs[0]),[re.sub(r"[가-힣]","가",re.sub(r"\d","9",x)) for x in rs[0]])
        rows+=rs
        if n*50<tot:
            el=pg.evaluate("i=>{const e=document.getElementById(i);if(e){e.click();return 1}return 0}",P+f"pglNavi_page_{n+1}")
            if not el: clk("pglNavi_nextPage_btn")
            else: pg.wait_for_timeout(5000)
    uniq={tuple(r) for r in rows}; print("읽은 줄",len(rows),"고유",len(uniq))
    day=collections.Counter(); hit=collections.Counter(); byday=collections.defaultdict(list)
    for r in uniq:
        d=next(re.sub(r"\D","",x) for x in r if re.fullmatch(r"20\d\d-?\d\d-?\d\d",x))
        ids=[re.sub(r"\D","",x)[:10] for x in r if re.match(r"\d{3}-?\d{2}-?\d{5}",x)]
        nums={int(x.replace(",","")) for x in r if re.fullmatch(r"-?[\d,]+",x) and x.replace(",","").strip("-")}
        day[d]+=1
        for k in F:
            if k[0] in ids:
                byday[d].append((k[0][-3:],k[1] in nums)); break
    print("작성일자별",sorted(day.items())); print("우리 명단 거래처가 있는 날",{d:(len(v),sum(x[1] for x in v)) for d,v in sorted(byday.items())})
