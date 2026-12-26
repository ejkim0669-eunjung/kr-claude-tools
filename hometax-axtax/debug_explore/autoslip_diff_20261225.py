# 읽기만: 미리보기(전체) txt ↔ 전송결과 txt 대조 — 항목별 예정/전송/남음/문제 (상호는 출력 안 함)
import re,sys,collections
sys.stdout.reconfigure(encoding="utf-8")
def rd(p):
    d=collections.defaultdict(dict)
    for l in open(p,encoding="utf-8"):
        c=l.rstrip("\n").split("\t")
        if len(c)>7 and c[3]=="결과":
            d[int(c[0])][re.match(r"\S+",c[7]).group()]=c[7]
        elif len(c)==1 or not c[0].isdigit(): continue
    return d
dry,ap=rd(sys.argv[1]),rd(sys.argv[2]); tot=collections.Counter()
def n(p,t): return sum(int(x.replace(",","")) for x in re.findall(p,t))
for i in sorted(set(dry)|set(ap)):
    for it in sorted(set(dry.get(i,{}))|set(ap.get(i,{}))):
        a,b=dry.get(i,{}).get(it,""),ap.get(i,{}).get(it,"")
        plan=n(r"(?:확정가능|가능) ([\d,]+)줄 \(dry",a)+n(r"대상 ([\d,]+)줄",a)
        sent=n(r"([\d,]+)줄 전송",b); left=n(r"남은 (?:확정)?가능 ([\d,]+)줄",b)
        no=n(r"못찾음 (\d+)",b); fail=n(r"실패 (\d+)",b)+n(r"못 고침 (\d+)",b)+n(r"빠짐 (\d+)",b); ex=n(r"확정제외 (\d+)줄",b)
        und=n(r"미추천 (\d+)줄",b)
        tot[it.split("(")[0] if it.startswith("통장") else it]+=sent; tot["합"]+=sent; tot["제외"]+=ex
        bad=re.findall(r"(?:멈춤|오류|못 고친|안 맞)[^|;]{0,160}",b)
        if left or no or fail or bad or plan!=sent or ex: print(i,it,f"예정{plan} 전송{sent} 남음{left} 못찾음{no} 실패{fail} 제외{ex} 미추천{und}",*bad)
print(dict(tot)); print("결과 없는 회사",sorted(set(dry)-set(ap)))
