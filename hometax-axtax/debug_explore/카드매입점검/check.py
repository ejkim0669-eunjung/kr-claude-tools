# 엑셀·화면 안 건드림: 줄_*.json → 7~11월(신고회사는 10~11월) 카드 매입 줄 판정 → 판정.json (2026-12-24)
import sys,os,glob,json,re,collections
sys.path.insert(0,r"C:\hometax-axtax")
import wehago_autoslip_send_axtax as A
sys.stdout.reconfigure(encoding="utf-8")
H=os.path.dirname(os.path.abspath(__file__))
ST={"1":"확정가능","4":"중복전표","5":"미추천","6":"삭제"}
NOGONG_ACCT=re.compile("접대|업무추진|차량유지|여비교통")
def judge(rows,lo,hi):
    """줄마다 문제 이름 목록. 이력 = 같은 가맹점(사업자번호) 확정 줄 전체."""
    done=[r for r in rows if r["ty_jungstat"]=="2"]
    hist=collections.defaultdict(collections.Counter); acct=collections.defaultdict(collections.Counter)
    for r in done:
        b=r.get("bisocial_no") or r["nm_trade"]; hist[b][r["ty_mth2"]]+=1; acct[b][r["nm_acctit_cha"].replace("(판)","")]+=1
    out=[]
    for r in rows:
        if not lo<=str(r["da_sbook"])<=hi: continue
        p=[]; st=r["ty_jungstat"]; b=r.get("bisocial_no") or r["nm_trade"]; ac=r["nm_acctit_cha"] or ""; vat=int(r.get("mn_vat") or 0)
        if st!="2": p.append("안보냄:"+ST.get(st,st))
        if r["ty_mth2"]=="57":
            if re.search("간이|면세",r["_biz"]): p.append("공제인데 간이·면세 가맹점")
            if vat==0: p.append("공제인데 부가세 0")
            if NOGONG_ACCT.search(ac): p.append("공제인데 불공제 계정")
            elif any(k in f"{r.get('bizcate','')} {r['nm_trade']}" for k in A.NOGONG_KW): p.append("공제인데 불공제 업종")
        elif r["ty_mth2"]=="3":
            if r["_biz"] in("일반","법인") and vat and not NOGONG_ACCT.search(ac) and not any(k in f"{r.get('bizcate','')} {r['nm_trade']}" for k in A.NOGONG_KW): p.append("불공제인데 공제 가능해 보임")
        else: p.append("유형 "+r["ty_mth2"])
        if len(hist[b])>1 and r["ty_mth2"]!=hist[b].most_common(1)[0][0]: p.append("같은 가맹점과 유형 다름")
        a=ac.replace("(판)","")
        if not a: p.append("차변계정 없음")
        elif len(acct[b])>1 and acct[b][a]*2<acct[b].most_common(1)[0][1]: p.append("같은 가맹점과 계정 다름")
        if not (r.get("nm_acctit_dae") or ""): p.append("대변계정 없음")
        out.append((r,p))
    return out
if __name__=="__main__":
    prot=set(json.load(open(os.path.join(H,"신고회사.json")))); res=[]; tot=collections.Counter()
    seen={}   # 두 회사에 같은 줄이 있으면 회사가 바뀌어 읽힌 것 → 멈춤
    for f in glob.glob(os.path.join(H,"줄_*.json")):
        for r in next(iter(json.load(open(f,encoding="utf-8"))["items"].values()),[]):
            if seen.setdefault((r["da_sbook"],r["sq_sbook"],r["mn_total"],r["nm_trade"]),f)!=f: raise SystemExit(f"같은 줄이 두 회사에 있음 {f} — 멈춤")
    for f in sorted(glob.glob(os.path.join(H,"줄_*.json")),key=lambda x:int(re.search(r"_(\d+)",x)[1])):
        d=json.load(open(f,encoding="utf-8")); rows=next(iter(d["items"].values()),[])
        out=judge(rows,"20261001" if d["idx"] in prot else "20260701","20261130")
        if not out: continue
        c=collections.Counter(x for _,p in out for x in p); tot+=c
        t=collections.Counter(r["ty_mth2"] for r,_ in out)
        print(d["idx"],d["kind"],"★신고(10~)" if d["idx"] in prot else "",f"{len(out)}줄 유형{dict(t)}",dict(c))
        res+=[{"idx":d["idx"],"name":d["name"],"p":p,**r} for r,p in out if p]
    json.dump(res,open(os.path.join(H,"판정.json"),"w",encoding="utf-8"),ensure_ascii=False)
    print("합",dict(tot))
