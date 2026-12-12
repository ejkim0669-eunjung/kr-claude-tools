# 미지급금(25300) 거래처 빈 줄 금액 = 같은 달(전표월=지급월) 사업소득자료 한 사람의 차인지급액(지급−소득세−지방세)이고, 그 금액인 사람이 그 달에 딱 한 명,
# 그 사람의 일반전표 거래처 코드가 하나일 때 → 넣을 목록(todo). 읽기만. 2026-12-10 사용자 '같은 달이면 코드 걸어도 돼'
import json, re, collections, unicodedata, sys
sys.stdout.reconfigure(encoding="utf-8")
d = r"C:\hometax-axtax\debug_explore\에이블투앤티포_통장확인\\"
G = [r for r in json.load(open(d + "일반전표_20261210.json", encoding="utf-8")) if r.get("da_date")]
k = lambda s: re.sub(r"\s|\(.*?\)", "", unicodedata.normalize("NFKC", str(s or ""))).upper()
amt = lambda r: int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0)
code = collections.defaultdict(set)
for r in G:
    c = str(r.get("cd_trade") or "").strip()
    if c: code[k(r.get("nm_trade"))].add(c)
M = collections.defaultdict(lambda: collections.defaultdict(set))   # 월 → 차인액 → 이름
for m in range(1, 13):
    for p in json.load(open(d + f"SWBU0102_{m:02d}_상세.json", encoding="utf-8")):
        for x in p["det"] or []:
            net = round(x["am_pay"]) - round(x["am_income"] or 0) - round(x["am_inhabit"] or 0)
            M[x["ym_pay"]][net].add(k(p["name"]))
res = collections.Counter(); todo = []
for r in G:
    if r["cd_acctit"] != "25300" or str(r.get("cd_trade") or "").strip(): continue
    ns = M[str(r["da_date"])[:6]].get(amt(r), set())
    if len(ns) != 1: res["금액 같은 사람 없음" if not ns else "금액 같은 사람 여럿"] += 1; continue
    n = next(iter(ns)); cs = code.get(n, set())
    if len(cs) != 1: res["거래처 코드 없음/여럿"] += 1; print("  코드 없음/여럿:", r["da_date"], r["no_acct"], n, len(cs)); continue
    nm = k(r.get("nm_remark"))
    res["넣기"] += 1
    todo.append(dict(da_date=r["da_date"], no_acct=str(r["no_acct"]), ty_gubn=str(r["ty_gubn"]), remark=r.get("nm_remark"), amt=amt(r), name=n, code=next(iter(cs)),
                     remark_name=n in nm or not re.search(r"[가-힣]{2,}\*\*", str(r.get("nm_remark")))))
json.dump(dict(todo=todo), open(d + "사업소득자_같은달_코드.json", "w", encoding="utf-8"), ensure_ascii=False)
print(dict(res)); print("넣기 구분", dict(collections.Counter(x["ty_gubn"] for x in todo)), "월", sorted(collections.Counter(str(x["da_date"])[4:6] for x in todo).items()))
for x in todo:
    if not x["remark_name"]: print("  적요 이름 다름:", x["da_date"], x["no_acct"], x["remark"], "→", x["name"])
