import sys,os,re,datetime,shutil,collections
sys.path.insert(0,r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
import openpyxl, invoice_list_axtax as il
S=os.path.dirname(os.path.abspath(__file__))
C=collections.Counter
f=openpyxl.load_workbook(os.path.join(S,"form.xlsx"),data_only=True)
def load(w):
    o=[]
    for r in range(7,w.max_row+1):
        g=lambda c:w[f"{c}{r}"].value
        if any(x.value is not None for x in w[r]): o.append({k:g(k) for k in "A B C D K L M N R S T U V W X AB AC AF AJ BG".split()}|{"r":r})
    return o
def biz(v):
    s=re.sub(r"\D","",str(int(v)) if isinstance(v,(int,float)) else str(v or "")).zfill(10)
    d=[int(x) for x in s]
    if len(s)!=10: return False
    t=sum(a*b for a,b in zip(d,[1,3,7,1,3,7,1,3]))+d[8]*5//10+d[8]*5
    return (10-t%10)%10==d[9]
D=load(f.worksheets[0]); P=load(f.worksheets[1])
for c in "A B C D W X BG".split(): print(c,C(str(x[c]) if c!="C" else "끝"+str(x[c])[-3:] for x in D))
print("앞시트",{c:C(str(x[c]) for x in P) for c in "B X".split()},len(P))
for x in D:
    e=[]
    if not biz(x["K"]): e.append("사업자번호 검증실패")
    if not biz(x["C"]): e.append("공급자번호 검증실패")
    for c in "K M N T U X AB".split():
        if x[c] in (None,""): e.append(c+" 빈칸")
    if not x["R"]: e.append("이메일 없음")
    elif not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+",str(x["R"])): e.append("이메일 형식")
    T,U=x["T"] or 0,x["U"] or 0
    if abs(U-T*.1)>=1: e.append("세액≠10%")
    if T!=(x["AB"] or 0)+(x["AJ"] or 0) or U!=x["AC"]: e.append("합계≠품목")
    if T<=0: e.append("0원 이하")
    if x["L"]: e.append("종사업장 있음")
    if "플레이모도" in str(x["M"]): e.append("★플레이모도")
    if e: print(x["r"],"행",e)
print("중복 사업자번호 행",[[x["r"] for x in D if x["K"]==k] for k,n in C(x["K"] for x in D).items() if n>1])
pk={str(x["K"]):x for x in P}; dk={str(x["K"]) for x in D}
print("앞시트 대비: 새 행",[x["r"] for x in D if str(x["K"]) not in pk],"빠진 앞시트행",[x["r"] for x in P if str(x["K"]) not in dk],"금액 바뀐 행",[x["r"] for x in D if str(x["K"]) in pk and pk[str(x["K"])]["T"]!=x["T"]])
b=os.path.join(S,"book.xlsx"); shutil.copy2(os.path.join(il.FOLDER,il.BOOK),b)
bw=openpyxl.load_workbook(b,data_only=True); w=bw.worksheets[0]
print("발행분 첫 시트",w.title,[ (x.coordinate,str(x.value)[:15]) for r in (3,4,5) for x in w[r] if isinstance(x.value,str)])
