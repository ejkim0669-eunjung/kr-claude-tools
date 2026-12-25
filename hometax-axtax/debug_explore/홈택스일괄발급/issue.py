import sys,re
sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
P="mf_txppWframe_"
import openpyxl,os
a=openpyxl.load_workbook(os.path.join(os.path.dirname(os.path.abspath(__file__)),"form.xlsx"),data_only=True).worksheets[0]
TOT=sum(a[f"T{r}"].value+a[f"U{r}"].value for r in range(7,51))
with sync_playwright() as pw:
    br=pw.chromium.connect_over_cdp("http://127.0.0.1:9333")
    pg=next(p for x in br.contexts for p in x.pages if "hometax.go.kr" in p.url)
    t=pg.evaluate("document.body.innerText")
    if not re.search(r"총 건수 : *44\b",t) or "현재 조회되는 사업자는" in t: sys.exit("화면 상태 다름 - 중단")
    def dlg(q):
        m=q.message; ok=q.type=="confirm" and (k:=re.fullmatch(r"전자세금계산서를 일괄발급하시겠습니까\?\s*발급한 전자세금계산서는 삭제가 불가능합니다\.\s*\(총 건수: 44, 총 합계금액: ([\d,]+)원?\)\s*※부가가치세가 면제되는 거래는 전자계산서를 발급하여야 합니다\.\s*",m)) and int(k[1].replace(",",""))==TOT
        print("DIALOG",q.type,"확인" if ok else "취소",re.sub(r"\d[\d,]{4,}","#",m))
        q.accept() if ok else q.dismiss()
    pg.on("dialog",dlg)
    n=len(pg.context.pages)
    pg.evaluate("i=>setTimeout(()=>document.getElementById(i).click(),50)",P+"btnBndlEtxivIsnAllTop"); pg.wait_for_timeout(12000)
    print("새창",[p.url for p in pg.context.pages[n:]])
    for fr in pg.frames:
        r=fr.evaluate("()=>[...document.querySelectorAll('.w2window,[class*=w2popup],[class*=layer],[role=dialog],#ML_window')].filter(e=>getComputedStyle(e).display!='none'&&e.getClientRects().length&&e.innerText.trim()).slice(0,4).map(e=>[e.id,e.className.toString().slice(0,60),e.innerText.slice(0,600),[...e.querySelectorAll('input[type=button],button')].map(b=>[b.id,b.value||b.innerText])])")
        for x in r: print(fr.url[:90],x)
