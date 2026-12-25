# 화면 안 건드림: 고칠 줄 2차 확정(2026-12-25). 규칙 = 같은 가맹점 이전 전표가 전부 불공제(3)면 유형·차변을 따름(7~10월 전송분이 이력을 무시함)
#   + pick.py 의 눈으로 정한 줄 + 간이·면세 + 새 회사 업종 줄. → 고칠줄.json
import json,re,sys,collections
sys.stdout.reconfigure(encoding="utf-8")
SKIP={76,69,89}   # 76=57 줄 부가세가 전부 0인 회사(간이 추정), 69=한미, 89=74와 같은 회사
PG=re.compile("나이스정보|토스|한국신용카드결제|결제네트웍스|사이버결제|이니시스|네이버파이|카카오페이|케이씨피|스마트로|섹타나인|다날|페이먼츠|헥토|갤럭시아")
prot=set(json.load(open("신고회사.json"))); R=json.load(open("규칙판정.json",encoding="utf-8"))
old={(o["idx"],o["key"]):o for o in json.load(open("고칠줄_1차.json",encoding="utf-8"))}
NEW=[(6,"기쁨약국","약국"),(46,"주식회사 에스지에너지","주유"),(46,"주식회사 명주","주유"),(46,"동교리순대국","접대비"),(68,"유창온누리약국","약국"),(68,"샤인약국","약국"),(68,"강남메디칼약국","약국"),(68,"세르보","모텔"),(68,"DH주차장","주차"),
 (75,"(주)대성주유소","주유"),(75,"신제천주유소","주유"),(75,"주식회사신태성","주유"),(75,"서울특별시강동구도시","주차")]
D={}
def hist(r,lo):
    i=r["idx"]
    if i not in D: D[i]=next(iter(json.load(open(f"줄_{i}.json",encoding="utf-8"))["items"].values()))
    k=(r["bisocial_no"],r["nm_trade"].strip())
    return [x for x in D[i] if x["ty_jungstat"]=="2" and str(x["da_sbook"])<lo and (x["bisocial_no"],x["nm_trade"].strip())==k]
out=[];left=[]
for r in R:
    if r["ty_mth2"]!="57" or r["ty_jungstat"]!="2" or r["idx"] in SKIP: continue
    i=r["idx"]; key=f"{r['da_sbook']}-{r['sq_sbook']}"; lo="20261001" if i in prot else "20260701"; assert lo<=str(r["da_sbook"])<="20261130"
    h=hist(r,lo); t={x["ty_mth2"] for x in h}; ac=collections.Counter(x["cd_acctit_cha"] for x in h); why=acct=None; p="/".join(r["p"])
    if (i,key) in old: why,acct=old[i,key]["why"],old[i,key]["acct"]
    elif t=={"3"}:
        same=ac[r["cd_acctit_cha"]]>0; pg=PG.search(r["nm_trade"])
        if (pg and len(h)>=5) or (not pg and (len(h)>=2 or same and re.search('주유|석유|유류|카드 및|신용판매',r.get('bizcate') or ''))): why=f"이전 {len(h)}건 전부 불공제"; acct=None if same else ac.most_common(1)[0][0]
    if not why and re.search("간이|면세",r["_biz"]) and "57" not in t and (i,key) not in old: why="간이·면세 가맹점"
    if not why and not h: why=next((w for a,n,w in NEW if a==i and r["nm_trade"].startswith(n)),None)
    if acct and acct in("25300","14600"): why=None
    if why: out.append({"idx":i,"name":r["name"],"key":key,"da":str(r["da_sbook"]),"total":int(r["mn_total"]),"nm":r["nm_trade"],"cha":r["cd_acctit_cha"],"dae":r["cd_acctit_dae"],"acct":acct,"why":why})
    else: left.append(r)
assert len({(o["idx"],o["key"]) for o in out})==len(out) and set(old)<={(o["idx"],o["key"]) for o in out}
json.dump(out,open("고칠줄.json","w",encoding="utf-8"),ensure_ascii=False,indent=1)
print(len(out),dict(collections.Counter(o["idx"] for o in out)))
for k,n in collections.Counter((o["idx"],o["nm"][:14],o["cha"],o["acct"],o["why"]) for o in out if (o["idx"],o["key"]) not in old).items(): print(n,*k)
print("남김",len(left)); 
for k,n in collections.Counter((r["idx"],r["nm_trade"][:14],r["cd_acctit_cha"],r["p"][0][:18]) for r in left).items(): 
    if "계정 다름" not in k[3]: print("  ",n,*k)
