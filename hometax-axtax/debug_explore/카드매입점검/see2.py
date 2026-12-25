import json,re,sys,collections,glob
sys.stdout.reconfigure(encoding="utf-8")
def L(i): 
    d=json.load(open(f"줄_{i}.json",encoding="utf-8")); return d["name"],next(iter(d["items"].values()),[])
for i,rx in((72,"푸르파파|파리바게뜨 위례|카페테리아24|메가엠지씨커피 위례광|엘지유플|여왕범"),(68,"백제불|에스케이텔|나이스평가|신한카드|한별불|술 밤"),(75,"유니드|꽃밭|얼음왕국|삼표|엘지유플"),(69,"덕평자연|대주산업"),(46,"운정구도일|운정드림"),(70,"한화커넥트|한국정보통신"),(73,"청량리|텔레콤|티머니모")):
    n,rows=L(i); print(i,n)
    c=collections.defaultdict(collections.Counter)
    for r in rows:
        if re.search(rx,r["nm_trade"]): c[r["nm_trade"][:12]][(str(r["da_sbook"])[4:6],r["ty_mth2"],r["cd_acctit_cha"])]+=1
    for k,v in c.items(): print("  ",k," ".join(f"{a}/{b}/{d}:{x}" for (a,b,d),x in sorted(v.items())))
prot=set(json.load(open("신고회사.json")))
print("접대비인데 57")
for f in glob.glob("줄_*.json"):
    i=int(re.search(r"\d+",f)[0]); n,rows=L(i); lo="20261001" if i in prot else "20260701"
    for r in rows:
        if r["ty_mth2"]=="57" and re.search("접대",r["nm_acctit_cha"] or "") and str(r["da_sbook"])>=lo: print(i,n,r["da_sbook"],r["nm_trade"],r["ty_jungstat"])
