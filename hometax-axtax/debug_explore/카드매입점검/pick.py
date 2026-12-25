# 화면 안 건드림: 규칙판정.json 중 '공제(57)로 갔지만 불공제(3)가 맞음'이 확실한 줄만 → 고칠줄.json (2026-12-25)
import json,re,sys,collections
sys.stdout.reconfigure(encoding="utf-8")
prot=set(json.load(open("신고회사.json"))); R=json.load(open("규칙판정.json",encoding="utf-8"))
FUEL=re.compile("주유|LPG|석유류|가스 판매")
# (명단번호, 상호 앞부분, 까닭, 바꿀 차변계정 또는 None) — 이력·업종을 눈으로 보고 정한 줄. 결제대행·용도가 섞인 가맹점은 넣지 않음
PICK=[(17,"법원행정처","이력 전부 불공제",None),(18,"법원행정처","이력 전부 불공제",None),(18,"（주）엘지씨엔에스","이력 전부 불공제",None),
 (17,"라운드","단란주점",None),(18,"룩(LOOK)모텔","여관업",None),(18,"온누리조약국","약국",None),(18,"주식회사 이엔아이","LPG 충전, 계정도 틀림","82200"),
 (33,"한국정보통신（주）","이력 115건 전부 불공제·지급수수료","83100"),(33,"주식회사스마트로","이력 전부 불공제",None),(33,"엠제이","주점업",None),
 (34,"문정역테라타워 관리단","주차장, 이력 전부 불공제",None),(43,"호텔탑스텐 주식회사","호텔, 이력 불공제",None),(44,"비전굿모닝약국","약국",None),
 (28,"코레일네트웍스（주）","철도 승차권",None),(28,"누브아 옥수점","미용업",None),(15,"아이러브펍","주점업",None),(15,"(주)에이텍티앤","차량용 단말기",None)]
out=[]
for r in R:
    if r["ty_mth2"]!="57" or r["ty_jungstat"]!="2": continue
    why=acct=None
    if "공제 불가" in "/".join(r["p"]): why="간이·면세 가맹점 또는 부가세 0"
    elif r["idx"]==15 and "차량유지" in r["nm_acctit_cha"] and FUEL.search(r.get("bizcate") or ""): why="주유(이 회사 주유는 이전에 불공제)"
    else:
        for i,n,w,a in PICK:
            if i==r["idx"] and str(r["nm_trade"]).startswith(n): why,acct=w,a
    if not why: continue
    lo="20261001" if r["idx"] in prot else "20260701"
    assert lo<=str(r["da_sbook"])<="20261130"
    out.append({"idx":r["idx"],"name":r["name"],"key":f"{r['da_sbook']}-{r['sq_sbook']}","da":str(r["da_sbook"]),"total":int(r["mn_total"]),"nm":r["nm_trade"],"cha":r["cd_acctit_cha"],"dae":r["cd_acctit_dae"],"acct":acct,"why":why})
assert len({(o["idx"],o["key"]) for o in out})==len(out)
json.dump(out,open("고칠줄.json","w",encoding="utf-8"),ensure_ascii=False,indent=1)
print(len(out),dict(collections.Counter(o["idx"] for o in out))); [print(n,*k) for k,n in collections.Counter((o["idx"],o["nm"][:14],o["cha"],o["acct"],o["why"]) for o in out).items()]
hit={(i,n) for i,n,*_ in PICK if any(o["idx"]==i and o["nm"].startswith(n) for o in out)}; print("안 잡힌 것",[(i,n) for i,n,*_ in PICK if (i,n) not in hit])
