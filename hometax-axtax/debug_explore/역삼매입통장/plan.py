"""카드매입 미전송 줄 → 같은 가맹점(사업자번호, 없으면 이름) 확정 줄의 유형·차변. 엑셀 전에 보는 표(읽기만)."""
import json,collections,re,sys
sys.stdout.reconfigure(encoding="utf-8"); C=collections.Counter
R=json.load(open("card.json",encoding="utf-8"))
k=lambda r:re.sub(r"\D","",r.get("bisocial_no") or "") or r["nm_trade"].strip()
ref=collections.defaultdict(list); nmref=collections.defaultdict(list)
for r in R:
    if r["ty_jungstat"]=="2": ref[k(r)].append(r); nmref[r["nm_trade"].strip()].append(r)
T=[r for r in R if r["ty_jungstat"] in("1","5")]
def h(r): return ref.get(k(r)) or nmref.get(r["nm_trade"].strip()) or []
if __name__=="__main__":
    print("fields",{f:C(str(r.get(f)) for r in T).most_common(6) for f in("_biz","ty_gongjea","freetax","jasan","chk_duplcha","gj_gubun","cd_acctit_dae","cd_ctrade","nm_dnf")})
    g=collections.defaultdict(list)
    for r in T: g[k(r)].append(r)
    for i,(kk,L) in enumerate(sorted(g.items(),key=lambda x:(not h(x[1][0]),x[1][0]["nm_trade"]))):
        H=C((x["ty_mth2"],x["nm_acctit_cha"]) for x in h(L[0]))
        print(i,len(L),L[0]["nm_trade"][:22],"|",L[0]["_biz"][:6],"|",(L[0].get("bizcond") or "")[:10],(L[0].get("bizcate") or "")[:16],"| 자릿수",max(len(str(int(float(x["mn_total"])))) for x in L),"vat0" if any(not int(float(x.get("mn_vat") or 0)) for x in L) else "","| 지금",dict(C((x["ty_mth2"],x["nm_acctit_cha"]) for x in L)),"| 이력",dict(H))
