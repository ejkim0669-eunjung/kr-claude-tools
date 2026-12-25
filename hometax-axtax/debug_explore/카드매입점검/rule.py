# 읽기만: 사용자 규칙(2026-12-05)으로 다시 판정 — 같은 가맹점의 기준기간 확정 줄 유형·차변 → 없으면 구분·업종(A.decide_buy). → 규칙판정.json
import sys,glob,re,json,collections
sys.path[:0]=[r"C:\hometax-axtax",r"C:\hometax-axtax\debug_explore\카드매입점검"]
import wehago_autoslip_send_axtax as A, check as C
sys.stdout.reconfigure(encoding="utf-8")
nm=lambda r:(r.get("bisocial_no") or "")+"|"+str(r["nm_trade"]).strip()
ac=lambda r:re.sub(r"^\(.\)","",r["nm_acctit_cha"] or "")
ODD=re.compile("환입|퇴직|충당|환차|잡이익|자본|기부")
def run(rows,lo):
    ref=collections.defaultdict(list)
    for r in rows:
        if r["ty_jungstat"]=="2" and str(r["da_sbook"])<lo: ref[nm(r)].append(r)
    out=[]
    for r in rows:
        if not lo<=str(r["da_sbook"])<="20261130": continue
        p=[]; h=ref.get(nm(r)); vat=int(r.get("mn_vat") or 0); m=r["ty_mth2"]
        if r["ty_jungstat"]!="2": p.append("안보냄:"+C.ST.get(r["ty_jungstat"],"?"))
        if ODD.search(ac(r)): p.append("엉뚱한 계정")
        if m=="57" and (not vat or re.search("간이|면세",r["_biz"])): p.append("공제 불가(간이·면세·부가세0)")
        if h:
            t=collections.Counter(x["ty_mth2"] for x in h); a=collections.Counter(ac(x) for x in h)
            top,n=t.most_common(1)[0]
            if m!=top: p.append(f"이력과 유형 다름({'전부' if n==len(h) else '섞임'} {top}→{m})")
            elif a[ac(r)]==0: p.append("이력과 계정 다름")
        else:
            want=A.decide_buy(dict(nm=r["nm_trade"],biz=r["_biz"],cate=r.get("bizcate") or "",cha=r["nm_acctit_cha"] or ""),True,{},None)[0]
            if not vat: want="3"
            if want!=m: p.append(f"새 가맹점 업종 기준 {want}→{m}")
        out.append((r,p,len(h or [])))
    return out
if __name__=="__main__":
    prot=set(json.load(open(C.H+"/신고회사.json"))); res=[]
    for f in sorted(glob.glob(C.H+"/줄_*.json"),key=lambda x:int(re.search(r"_(\d+)",x)[1])):
        d=json.load(open(f,encoding="utf-8")); i=d["idx"]; rows=next(iter(d["items"].values()),[])
        o=run(rows,"20261001" if i in prot else "20260701")
        if o: print(i,"신고" if i in prot else "",len(o),"이력있음",sum(n>0 for *_,n in o),dict(collections.Counter(x for _,p,_ in o for x in p)))
        res+=[{"idx":i,"name":d["name"],"p":p,"이력":n,**r} for r,p,n in o if p]
    json.dump(res,open(C.H+"/규칙판정.json","w",encoding="utf-8"),ensure_ascii=False); print("합",len(res))
