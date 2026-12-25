import sys,re,collections
sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from openpyxl.styles import Font
from playwright.sync_api import sync_playwright
a=openpyxl.load_workbook("form.xlsx",data_only=True).worksheets[0]
D=lambda v:re.sub(r"\D","",str(v))
E=collections.Counter((D(a[f"K{r}"].value).zfill(10),int(a[f"T{r}"].value),int(a[f"U{r}"].value)) for r in range(7,51))
P="mf_txppWframe_"
with sync_playwright() as pw:
    br=pw.chromium.connect_over_cdp("http://127.0.0.1:9333",timeout=20000)
    pg=next(p for x in br.contexts for p in x.pages if "hometax.go.kr" in p.url)
    pg.on("dialog",lambda q:(print("DIALOG",q.message),q.dismiss()))
    g=pg.evaluate("()=>{try{return $p.getComponentById('mf_txppWframe_grdBndlEtxivIsn').getAllJSON().map(x=>[x.apprvNo,x.chk,x.statusValue])}catch(e){return null}}")
    print("발급화면 승인번호 있는 줄",g and sum(bool(x[0]) for x in g))
    pg.evaluate("document.getElementById('menuAtag_0104020100').click()")
    pg.wait_for_selector("#"+P+"trigger50",timeout=20000); pg.wait_for_timeout(2500)
    clk=lambda i,w:(pg.evaluate("i=>document.getElementById(i).click()",P+i),pg.wait_for_timeout(w))
    clk("btnChk11",1000)
    print([pg.evaluate("i=>document.getElementById(i).value",P+i) for i in("inqrDtStrt_input","inqrDtEnd_input")])
    pg.select_option("#"+P+"selectbox90",label="50"); clk("trigger50",4000); clk("btnDownload3",4000)
    t=pg.evaluate("document.body.innerText")
    if "현재 조회되는 사업자는" in t: sys.exit("수임처 상태 - 중단")
    tot=int(re.search(r"총\s*([\d,]+)\s*건",t)[1].replace(",","")); print("총",tot)
    rows=[]
    for n in range(1,(tot+49)//50+1):
        rows+=pg.evaluate("""()=>[...document.querySelectorAll('#mf_txppWframe tbody tr')].filter(e=>e.getClientRects().length).map(e=>[...e.cells].map(c=>c.innerText.trim())).filter(c=>c.length==29)""")
        if n*50<tot: clk(f"pglNavi_page_{n+1}",4000)
rows=[r for r in {r[14]:r for r in rows if r[14]}.values() if D(r[2])=="20261224"]
N=lambda v:int(v.replace(",",""))
G=collections.Counter()
for r in rows: G[(D(r[5])[:10] if (D(r[5])[:10],N(r[12]),N(r[13])) in E else D(r[6])[:10],N(r[12]),N(r[13]))]+=1
print("12/24 작성분",len(rows),"승인번호 고유",len({r[14] for r in rows}))
print("명단에 있는데 발급 안 됨",sum((E-G).values()),"명단 밖·중복",sum((G-E).values()))
print("발급일자",collections.Counter(r[3] for r in rows),"전송일자",collections.Counter(r[4] for r in rows),"종류",collections.Counter((r[15],r[16]) for r in rows),"품목",collections.Counter(r[10] for r in rows) if len({r[10] for r in rows})<4 else "")
print("공급대가 합 같음",sum(N(r[11]) for r in rows)==sum(k[1]*c+k[2]*c for k,c in E.items()))
if rows:
    wb=openpyxl.Workbook(); s=wb.active; s.title="발급결과"
    s.append(["작성일자","발급일자","전송일자","공급받는자 등록번호","상호","대표자","합계금액","공급가액","세액","승인번호"])
    for r in rows:
        k=D(r[5])[:10]; b=r[5] if any(e[0]==k for e in E) else r[6]
        s.append([r[2],r[3],r[4],b,r[8],r[9],N(r[11]),N(r[12]),N(r[13]),r[14]])
    s.append(["합계",f"{len(rows)}건",None,None,None,None]+[sum(N(r[i]) for r in rows) for i in(11,12,13)])
    for c in s[1]+s[s.max_row]: c.font=Font(bold=True)
    for q,wd in zip("ABCDEFGHIJ",(12,12,12,18,30,12,14,14,14,30)): s.column_dimensions[q].width=wd
    for row in s.iter_rows(min_row=2,min_col=7,max_col=9):
        for c in row: c.number_format="#,##0"
    s.freeze_panes="A2"; p=r"C:\hometax-axtax\백업\세금계산서발행\2026-12_홈택스_발급결과_승인번호.xlsx"; wb.save(p); print(p)
