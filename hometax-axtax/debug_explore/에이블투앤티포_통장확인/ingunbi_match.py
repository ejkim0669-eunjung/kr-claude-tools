# 월별 인건비 엑셀(10월·11월 시트)의 사업소득자 줄(소득세 있고 국민연금 없음) ↔ 일반전표 미지급금(25300) 거래처 빈 줄. 읽기만, 결과 json.
# 짝: ① 차변(통장 출금) 줄 금액 = 실지급액, 같은 달, 그 금액 사람 하나  ② 계상 전표 대변 줄 금액 = 실지급액(같은 달 한 사람)
import json, re, sys, collections, unicodedata, datetime, openpyxl
sys.stdout.reconfigure(encoding="utf-8")
d = r"C:\hometax-axtax\debug_explore\에이블투앤티포_통장확인\\"
X = r"C:\Users\admin\Desktop\1. 김은정 거래처\1.법인\2026년 법인자료\에이블투앤티포\원천\11월\■ 에이블투앤티포_월별 인건비_26년.xlsx"
k = lambda s: re.sub(r"\s|\(.*?\)", "", unicodedata.normalize("NFKC", str(s or ""))).upper()
wb = openpyxl.load_workbook(X, data_only=True)
RAW = {}
P = []   # (월, 입금일, 이름, 실지급액)
for sh in ("10월", "11월"):
    for r in wb[sh].iter_rows(min_row=5, values_only=True):
        name, inc, pen, net, day = r[4], r[13], r[9], r[18], r[2]
        if not name or not isinstance(net, (int, float)) or not inc or pen: continue
        if isinstance(day, (int, float)): day = (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(day)))
        if isinstance(day, datetime.datetime): day = day.date()
        P.append(("2026" + sh[:-1].zfill(2), str(day), k(name), round(net))); RAW[k(name)] = str(name)
print("엑셀 사업소득자 줄", len(P), collections.Counter(x[0] for x in P))
G = [r for r in json.load(open(d + "일반전표_20261210.json", encoding="utf-8")) if r.get("da_date")]
amt = lambda r: int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0)
code = collections.defaultdict(set)
for r in G:
    c = str(r.get("cd_trade") or "").strip()
    if c: code[k(r.get("nm_trade"))].add(c)
reg = {k(r["nm_krname"]) for r in json.load(open(d + "SWBU0101_등록.json", encoding="utf-8"))}
byamt = collections.defaultdict(set)
for ym, day, n, net in P: byamt[(ym, net)].add(n)
res = collections.Counter(); todo = []; left = []
for r in G:
    if r["cd_acctit"] != "25300" or str(r.get("cd_trade") or "").strip() or str(r["da_date"])[:6] not in ("202610", "202611"): continue
    ns = byamt.get((str(r["da_date"])[:6], amt(r)), set())
    rm = k(r.get("nm_remark"))
    if len(ns) != 1:
        res["엑셀 금액 짝 없음" if not ns else "금액 같은 사람 여럿"] += 1
        left.append((r["da_date"], r["no_acct"], r["ty_gubn"], r.get("nm_remark"), len(ns))); continue
    n = next(iter(ns)); cs = code.get(n, set())
    named = re.search(r"[가-힣A-Z]{2,}\*\*", str(r.get("nm_remark")))
    toks = [t for t in re.split(r"[()]", re.sub(r"\s", "", unicodedata.normalize("NFKC", RAW[n])).upper()) if t]
    if named and not any(t[:4] in rm for t in toks): res["적요 이름 다름"] += 1; left.append((r["da_date"], r["no_acct"], r["ty_gubn"], r.get("nm_remark"), n)); continue
    if len(cs) != 1: res["거래처 코드 없음/여럿"] += 1; left.append((r["da_date"], r["no_acct"], r["ty_gubn"], r.get("nm_remark"), n, "코드", len(cs))); continue
    res["넣기"] += 1
    todo.append(dict(da_date=r["da_date"], no_acct=str(r["no_acct"]), ty_gubn=str(r["ty_gubn"]), remark=r.get("nm_remark"), amt=amt(r), name=n, code=next(iter(cs))))
json.dump(dict(todo=todo), open(d + "인건비엑셀_코드.json", "w", encoding="utf-8"), ensure_ascii=False)
print(dict(res))
for x in todo: print("  넣기", x["da_date"], x["no_acct"], x["ty_gubn"], x["remark"], "→", x["name"])
print("남음 구분", collections.Counter((str(x[2]), "플리/보증금" if re.search("플리|보증금", str(x[3])) else "기타") for x in left))
for x in left:
    if not re.search("플리|보증금", str(x[3])): print("  남음", *x)
