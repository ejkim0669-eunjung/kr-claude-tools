# 일반전표 미지급금(25300) 거래처 빈 줄 중 적요에 사업소득자(SWBU0101 등록) 이름이 하나 들어 있고, 그 이름의 일반전표 거래처 코드가 하나인 줄 → 넣을 목록 json. 읽기만.
import json, re, collections, unicodedata, sys
sys.stdout.reconfigure(encoding="utf-8")
d = r"C:\hometax-axtax\debug_explore\에이블투앤티포_통장확인\\"
G = [r for r in json.load(open(d + "일반전표_20261210.json", encoding="utf-8")) if r.get("da_date")]
L = json.load(open(d + "SWBU0101_등록.json", encoding="utf-8"))
k = lambda s: re.sub(r"\s", "", unicodedata.normalize("NFKC", str(s or ""))).upper()
names = {k(r["nm_krname"]) for r in L if len(k(r["nm_krname"])) >= 2}
code = collections.defaultdict(set)
for r in G:
    c = str(r.get("cd_trade") or "").strip()
    if c:
        code[k(r.get("nm_trade"))].add(c)
res = collections.Counter(); todo = []; left = []
for r in G:
    if r["cd_acctit"] != "25300" or str(r.get("cd_trade") or "").strip():
        continue
    rm = k(r.get("nm_remark"))
    hit = [n for n in names if n in rm]
    hit = [n for n in hit if not any(n != m and n in m for m in hit)]
    if len(hit) != 1:
        res["사업소득자 아님" if not hit else "이름 여럿"] += 1; continue
    cs = code.get(hit[0], set())
    t = "넣기" if len(cs) == 1 else ("거래처 등록 없음" if not cs else "코드 여럿")
    res[t] += 1
    (todo if t == "넣기" else left).append(dict(da_date=r["da_date"], no_acct=str(r["no_acct"]), ty_gubn=str(r["ty_gubn"]), remark=r.get("nm_remark"),
                                             amt=int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0), name=hit[0], code=next(iter(cs)) if t == "넣기" else "", why=t))
json.dump(dict(todo=todo, left=left), open(d + "사업소득자_미지급금_코드.json", "w", encoding="utf-8"), ensure_ascii=False)
print("미지급금 거래처 빈 줄 판정:", dict(res))
print("넣기 월:", sorted(collections.Counter(str(x["da_date"])[4:6] for x in todo).items()), "구분:", dict(collections.Counter(x["ty_gubn"] for x in todo)))
print("등록 없음 사람 수:", len({x["name"] for x in left if x["why"] == "거래처 등록 없음"}))
