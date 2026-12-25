import sys,os
sys.path.insert(0,r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
import openpyxl, invoice_list_axtax as il, axtax_common as c
S=os.path.dirname(os.path.abspath(__file__))
f=openpyxl.load_workbook(os.path.join(S,"form.xlsx"),data_only=True)
v=lambda w,r,k:w[f"{k}{r}"].value
a,p=f.worksheets[:2]
diff={}
for r in range(6,51):
    for x in a[r]:
        y=p[x.coordinate].value
        if x.value!=y: diff.setdefault(x.column_letter,[]).append(r)
print("앞달 시트와 다른 열",{k:(len(q) if len(q)>5 else q) for k,q in diff.items()})
print("15·27행 같은 상호",v(a,15,"M")==v(a,27,"M"),"같은 금액",v(a,15,"T")==v(a,27,"T"),"같은 품목",v(a,15,"X")==v(a,27,"X"),"앞달도 둘",v(p,15,"K")==v(p,27,"K"))
b=openpyxl.load_workbook(os.path.join(S,"book.xlsx"),data_only=True)
print([w.title for w in b][:4])
w=next(w for w in b if w.title.strip()=="26년 12월")
B=[{"row":r,"name":v(w,r,"B"),"amt":v(w,r,"C")} for r in range(6,121) if v(w,r,"B") and not str(v(w,r,"B")).replace(" ","").endswith("계")]
F=[{"row":r,"name":v(a,r,"M"),"amt":v(a,r,"T")} for r in range(7,51)]
L,n=il.match(B,F); print(n)
for l in L:
    if not l.startswith(("[같음","[발행분에만")): print(l.split("]")[0]+"]")
print("playmodo 발행분 행",[d["row"] for d in B if "플레이모도" in str(d["name"])])
from playwright.sync_api import sync_playwright
with sync_playwright() as pw:
    br=pw.chromium.connect_over_cdp("http://127.0.0.1:9333")
    for ctx in br.contexts:
        for pg in ctx.pages:
            if "hometax" in pg.url:
                t=pg.evaluate("document.body.innerText")
                print(pg.url[:200]); print("로그아웃글자","로그아웃" in t, "로그인글자","로그인" in t, len(t)); print(t[:900].replace("\n"," | "))
