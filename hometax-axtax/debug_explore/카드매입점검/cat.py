import json,re,sys,collections
sys.stdout.reconfigure(encoding="utf-8")
L=lambda i:next(iter(json.load(open(f"줄_{i}.json",encoding="utf-8"))["items"].values()),[])
prot=set(json.load(open("신고회사.json")))
cats={"주유":"주유|LPG|석유류|유류","주차":"주차","통행":"고속도로(?!휴게)|터널","정비":"자동차|타이어|세차","약국":"약국|양약|의약품","통신":"통신업|이동전화","휴게소":"휴게소","면세":None}
for i in (2,6,46,68,69,70,72,73,75):
    lo="20261001" if i in prot else "20260701"
    for c,rx in cats.items():
        o={}
        for w in(0,1):
            o[w]=dict(collections.Counter(r["ty_mth2"] for r in L(i) if r["ty_jungstat"]=="2" and (str(r["da_sbook"])>=lo)==bool(w) and ((r["_biz"]=="면세") if rx is None else re.search(rx,(r.get("bizcate") or "")) and not(c=="통행" and "휴게" in r["bizcate"]))))
        if o[0] or o[1]: print(i,c,"이전",o[0],"점검",o[1])
r76=L(76); print("76",len(r76),collections.Counter((r["ty_mth2"],r["_biz"],bool(int(r.get("mn_vat") or 0)),str(r["da_sbook"])[:6]) for r in r76).most_common(30))
print({k:v for k,v in r76[0].items()})
print(json.load(open("줄_76.json",encoding="utf-8"))["name"])
for r in L(68):
    if "한일축산" in r["nm_trade"] or "대일굴비" in r["nm_trade"]: pass
print("68 58:",collections.Counter((r["ty_mth2"],r["_biz"],bool(int(r.get("mn_vat") or 0)),r["nm_trade"][:10]) for r in L(68) if re.search("한일축산|대일굴비|연자떡집|박달재|참사랑",r["nm_trade"])))
print("68 58 월별",collections.Counter((str(r["da_sbook"])[:6],r["ty_mth2"]) for r in L(68) if r["ty_mth2"]=="58"))
for i in(85,86): print(i,json.load(open(f"줄_{i}.json",encoding="utf-8"))["name"],sorted(collections.Counter((str(r["da_sbook"])[:6],r["ty_mth2"],r["ty_jungstat"]) for r in L(i)).items()))
print("6 나이스",sorted(collections.Counter((str(r["da_sbook"])[:6],r["ty_mth2"],r["cd_acctit_cha"]) for r in L(6) if "나이스정보" in r["nm_trade"]).items()))
