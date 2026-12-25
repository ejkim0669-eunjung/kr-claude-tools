import sys,re,collections
sys.path.insert(0,r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import openpyxl, invoice_list_axtax as il
from openpyxl.styles import Font,PatternFill
from playwright.sync_api import sync_playwright
with sync_playwright() as pw:
    br=pw.chromium.connect_over_cdp("http://127.0.0.1:9333",timeout=20000)
    pg=next(p for x in br.contexts for p in x.pages if "hometax.go.kr" in p.url)
    g=pg.evaluate("()=>$p.getComponentById('mf_txppWframe_grdBndlEtxivIsn').getAllJSON()")
a=openpyxl.load_workbook("form.xlsx",data_only=True).worksheets[0]
w=openpyxl.load_workbook(r"C:\Users\admin\Desktop\2026년 12월 세금계산서 발행리스트-김은정.xlsx",data_only=True).worksheets[0]
nm=lambda s:re.sub(r"㈜|\(주\)|（주）|주식회사|주식히사|\s","",str(s))
L=[(r,w[f"B{r}"].value,w[f"C{r}"].value or 0,w[f"D{r}"].value or 0) for r in range(6,56) if w[f"B{r}"].value and not str(w[f"B{r}"].value).replace(" ","").endswith("계")]
H=[(i+7,x["dmnrTnmNm"],int(x["splCft"]),int(x["txamt"]),int(x["sumAmt"])) for i,x in enumerate(g)]
print("홈택스 줄",len(H),"양식과 다른 행",[h[0] for h in H if (h[2],h[3])!=(a[f"T{h[0]}"].value,a[f"U{h[0]}"].value) or h[4]!=h[2]+h[3]])
# 리스트 줄 ↔ 홈택스 줄: 상호 완전일치 우선, 없으면 세 글자
used=set(); out=[]
for exact in (1,0):
    for l in L:
        if any(o[0]==l[0] for o in out) or not l[2]: continue
        m=[h for h in H if h[0] not in used and (nm(h[1])==nm(l[1]) if exact else il.key(h[1])==il.key(l[1]))]
        if m and (exact or len({nm(h[1]) for h in m})==1):
            used|={h[0] for h in m}; out.append((l[0],l[1],l[2],l[3],",".join(str(h[0]) for h in m),sum(h[2] for h in m),sum(h[3] for h in m)))
for l in L:
    if not l[2]: out.append((*l,"-",0,0))
    elif not any(o[0]==l[0] for o in out): out.append((*l,"없음",0,0))
out.sort()
bad=[o[0] for o in out if (o[2],o[3])!=(o[5],o[6])]
print("리스트 줄",len(out),"다른 리스트행",bad,"짝 없는 홈택스행",[h[0] for h in H if h[0] not in used])
S=lambda i,X:sum(x[i] for x in X)
print("합계 같음",S(2,L)==S(2,H),S(3,L)==S(3,H),"리스트 맨끝 합계줄과 같음",w["C57"].value==S(2,H),w["D57"].value==S(3,H))
wb=openpyxl.Workbook(); s=wb.active; s.title="금액대조"
s.append(["리스트 행","상호","리스트 공급가액","리스트 세액","양식(홈택스) 행","홈택스 공급가액","홈택스 세액","홈택스 합계금액","결과"])
for o in out: s.append([*o,o[5]+o[6],"0원(발행 안 함)" if not o[2] else "같음" if o[0] not in bad else "다름"])
s.append(["합계","",S(2,L),S(3,L),f"{len(H)}건",S(2,H),S(3,H),S(4,H),"같음" if S(2,L)==S(2,H) and S(3,L)==S(3,H) else "다름"])
for r in (1,s.max_row):
    for c in s[r]: c.font=Font(bold=True); c.fill=PatternFill("solid",fgColor="DDEBF7")
for col,wd in zip("ABCDEFGHI",(10,30,16,14,16,16,14,16,16)): s.column_dimensions[col].width=wd
for row in s.iter_rows(min_row=2):
    for c in row:
        if c.column_letter in "CDFGH": c.number_format="#,##0"
s.freeze_panes="A2"
p=r"C:\hometax-axtax\백업\세금계산서발행\2026-12_홈택스_발행리스트_금액대조.xlsx"; wb.save(p); print(p,openpyxl.load_workbook(p).active.max_row)
