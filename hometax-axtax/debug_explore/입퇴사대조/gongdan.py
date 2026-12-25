"""공단 12월 자료(바탕화면\\사회보험_YYYY년M월) → {회사: {보험: [{name,birth,[enter,leave]}]}}. 건강·연금은 PDF, 고용은 엑셀."""
import glob,os,re,sys
import openpyxl,pdfplumber
from concurrent.futures import ThreadPoolExecutor
KEYS={"건강":"건강보험개인별내역_*.pdf","연금":"국민연금_2차최종결정내역_*.pdf","고용":"당월보험료부과내역조회(고용)_*.xlsx"}
def pdf_text(f):
    with pdfplumber.open(f) as q: return "\n".join(p.extract_text() or "" for p in q.pages)
def health(f):
    """'성명 보수월액 산출보험료' 줄 바로 아래 '주민번호 요양 …' 줄 → 한 사람."""
    L=pdf_text(f).splitlines(); out=[]
    for i,s in enumerate(L):
        m=re.match(r"(\d{6})-\d\*+ 요양",s)
        if m:
            out.append({"name":re.sub(r"\s+[\d,\-].*$","",L[i-1]).strip(),"birth":m[1]})
    return out
def pension(f):
    return [{"name":m[1].strip(),"birth":m[2]} for m in re.finditer(r"(?m)^\d+ (\D+?) (\d{6})-[\d*]{7}",pdf_text(f))]
def goyong(f):
    ws=openpyxl.load_workbook(f,data_only=True).active; rows=list(ws.iter_rows(values_only=True))
    h=[re.sub(r"\s","",str(x or "")) for x in rows[0]]; ix={k:h.index(k) for k in("근로자명","생년월일","고용일","고용종료일")}; d=lambda v:re.sub(r"\D","",str(v or ""))
    return [{"name":str(r[ix["근로자명"]]).strip(),"birth":d(r[ix["생년월일"]])[-6:],"enter":d(r[ix["고용일"]])[:8],"leave":d(r[ix["고용종료일"]])[:8]} for r in rows[2:] if str(r[0] or "").strip().isdigit() and r[ix["근로자명"]]]
def read(folder):
    jobs=[]
    for d in sorted(os.listdir(folder)):
        p=os.path.join(folder,d)
        if os.path.isdir(p):
            for k,g in KEYS.items():
                for f in glob.glob(os.path.join(glob.escape(p),g)): jobs.append((d,k,f))
    with ThreadPoolExecutor(4) as ex: res=list(ex.map(lambda j:{"건강":health,"연금":pension,"고용":goyong}[j[1]](j[2]),jobs))
    out={}
    for (d,k,_),r in zip(jobs,res): out.setdefault(d,{})[k]=r
    return out
if __name__=="__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    F=r"C:\Users\admin\Desktop\사회보험_2026년12월"
    for i,(d,v) in enumerate(read(F).items(),1):
        # 검산: 건강 PDF 쪽수 표시 인원·연금 '당월분 산출인원'
        chk=""
        f=glob.glob(os.path.join(glob.escape(os.path.join(F,d)),KEYS["연금"]))
        if f:
            m=re.search(r"(\d+) 명 당월분 산출인원",pdf_text(f[0])); chk=f"연금 표기 {m[1] if m else '?'}명"
        print(i,{k:len(x) for k,x in v.items()},chk,"고용종료 있음",sum(bool(x["leave"]) for x in v.get("고용",[])),"빈이름",sum(not x["name"] or bool(re.search(r"[\d,]",x["name"])) for y in v.values() for x in y))
