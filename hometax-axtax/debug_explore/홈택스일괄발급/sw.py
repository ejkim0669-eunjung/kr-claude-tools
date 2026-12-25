import sys,re,os
sys.path.insert(0,r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import axtax_common as c, openpyxl
from playwright.sync_api import sync_playwright
S=os.path.dirname(os.path.abspath(__file__)); d=os.path.join(S,"form.xlsx")
c.excel_batch([(r"C:\Users\admin\Desktop\1. 김은정 거래처\세금계산서 양식-수정.xls",d,51)])
a=openpyxl.load_workbook(d,data_only=True).worksheets[0]
sup={re.sub(r"\D","",str(a[f"C{r}"].value)) for r in range(7,51)}; rec={re.sub(r"\D","",str(a[f"K{r}"].value)).zfill(10) for r in range(7,51)}
print("공급자 번호 종류",len(sup))
with sync_playwright() as pw:
    br=pw.chromium.connect_over_cdp("http://127.0.0.1:9333")
    pg=next(p for x in br.contexts for p in x.pages if "hometax.go.kr" in p.url)
    pg.on("dialog",lambda q:(print("DIALOG",q.type,q.message),q.accept()))
    pg.evaluate("document.getElementById('mf_txppWframe_UTEETZZA21_wframe_btnUserChg').click()"); pg.wait_for_timeout(6000)
    T=lambda:pg.evaluate("document.body.innerText")
    t=T(); print(re.findall(r"\[ 현재.*?\]",t))
    pop=pg.evaluate("()=>[...document.querySelectorAll('.w2window,[class*=w2popup]')].filter(e=>e.offsetParent||getComputedStyle(e).position=='fixed'&&getComputedStyle(e).display!='none').map(e=>e.id+' '+e.innerText.slice(0,300))"); print("팝업",pop)
    m=re.search(r"현재 조회되는 사업자는\s*([\d-]+)",t); now=m and m.group(1).replace("-","")
    print("현재 사업자 == 양식 공급자:", {now}==sup)
    if {now}!=sup: sys.exit()
    # 매출 · 작성일자 1개월 조회
    pg.evaluate("document.getElementById('mf_txppWframe_btnChk1').click()"); pg.wait_for_timeout(1500)
    print([pg.evaluate("i=>document.getElementById(i).value",i) for i in("mf_txppWframe_inqrDtStrt_input","mf_txppWframe_inqrDtEnd_input")])
    pg.evaluate("document.getElementById('mf_txppWframe_trigger50').click()"); pg.wait_for_timeout(6000)
    t=T(); print("총",re.findall(r"총 \|? ?\n?\s*([\d,]+)\s*\n?\s*건",t))
    rows=pg.evaluate("()=>[...document.querySelectorAll('#mf_txppWframe tr')].filter(e=>e.offsetParent&&/^\\s*(선택)?\\s*20\\d\\d/.test(e.innerText)).map(e=>e.innerText)")
    print("보이는 줄",len(rows))
    for r in rows[:12]:
        n={x.replace("-","") for x in re.findall(r"\d{3}-\d{2}-\d{5}",r)}
        print(re.findall(r"20\d\d-?\d\d-?\d\d",r)[:3],"명단안" if n&rec else "명단밖")
