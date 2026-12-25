import sys,os,shutil
sys.path.insert(0,r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
import openpyxl, invoice_list_axtax as il
S=os.path.dirname(os.path.abspath(__file__))
src=r"C:\Users\admin\Desktop\2026년 12월 세금계산서 발행리스트-김은정.xlsx"
d=os.path.join(S,"list.xlsx"); shutil.copy2(src,d)
wb=openpyxl.load_workbook(d,data_only=True); w=wb.worksheets[0]
print([x.title for x in wb],w.max_row,"수정",os.path.getmtime(src)); print([str(x.value)[:14] for x in w[5]], str(w["A1"].value)[:40])
a=openpyxl.load_workbook(os.path.join(S,"form.xlsx"),data_only=True).worksheets[0]
B=[];tot=[]
for r in range(6,w.max_row+1):
    n=w[f"B{r}"].value
    if not n:
        if any(x.value is not None for x in w[r]): print("상호 빈 줄",r,[(x.coordinate,type(x.value).__name__) for x in w[r] if x.value is not None])
        continue
    if str(n).replace(" ","").endswith("계"): tot.append((r,w[f"C{r}"].value,w[f"D{r}"].value)); continue
    B.append({"row":r,"name":n,"amt":w[f"C{r}"].value,"tax":w[f"D{r}"].value,"hidden":w.row_dimensions[r].hidden})
F=[{"row":r,"name":a[f"M{r}"].value,"amt":a[f"T{r}"].value,"tax":a[f"U{r}"].value} for r in range(7,51)]
L,c=il.match(B,F); print("리스트 줄",len(B),"0원",sum(not x["amt"] for x in B),"양식 줄",len(F),c)
for l in L:
    if not l.startswith(("[같음]","[발행분에만")):
        import re
        print(l.split("]")[0]+"]","리스트행",re.findall(r"(\d+)행",l.split("|")[1]),"양식행",re.findall(r"(\d+)행",l.split("|")[2]))
sB=sum(x["amt"] or 0 for x in B); sF=sum(x["amt"] for x in F)
print("공급가액 합 같음",sB==sF,"세액 합 같음",sum(x["tax"] or 0 for x in B)==sum(x["tax"] for x in F))
print("합계줄",[(r,q==sB) for r,q,_ in tot])
print("리스트 세액≠10%",[x["row"] for x in B if abs((x["tax"] or 0)-(x["amt"] or 0)*.1)>=1],"숨김",[x["row"] for x in B if x["hidden"]])
print("비고 있는 행",[r["row"] for r in B if w[f"E{r['row']}"].value])
print("플레이모도 리스트행",[x["row"] for x in B if "플레이모도" in x["name"]])
open(os.path.join(S,"cmp.txt"),"w",encoding="utf-8-sig").write("\n".join(L))
