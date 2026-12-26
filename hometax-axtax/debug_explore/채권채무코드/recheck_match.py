# 읽기만(브라우저 안 씀): 남은 빈 줄 ↔ 거래처등록(상호·대표자) + 적요의 사람·회사 부분만 같은 전례 → 후보 출력(넣지 않음)
# 먼저: trade_master.py 번호,… / wehago_trade_code_from_axtax.py --fresh.  python -I recheck_match.py [--selftest]
import json, glob, os, re, sys, collections
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_trade_code_axtax as T, wehago_book_check_axtax as B, wehago_trade_code_inv_axtax as V
D = os.path.dirname(os.path.abspath(__file__))
BANK = r"^(국민|우리|하나|신한|기업|농협|카뱅|카카오|토스|새마을|신협|수협|우체국|케이|부산|대구|SC|씨티|아이엠)(은행|뱅크)?"
def who(t):   # '국민박재현(벌룬 **광고' → '박재현벌룬'
    return re.sub(r"[()\s]", "", re.sub(BANK, "", B.key(t).split("**")[0]))
if "--selftest" in sys.argv:
    assert who("국민박재현(벌룬 **광고") == who("국민박재현(벌룬") == "박재현벌룬"; print("selftest 통과"); sys.exit()
load = lambda f: json.load(open(f, encoding="utf-8"))
n = 0
for f in sorted(glob.glob(os.path.join(D, "전체빈줄", "plan_*.json"))):
    k = os.path.basename(f)[5:-5]; g, m = os.path.join(D, "전체빈줄", f"gl_{k}.json"), os.path.join(D, f"거래처등록_{k}.json")
    L = [o for o in load(f) if not o["code"] and not o.get("결과") and o["상태"] != "이체제외"]
    if "_" in k or not L or not os.path.exists(g): continue
    if not os.path.exists(m): print(k, "거래처등록 안 읽음 — 전례만 봄")
    R = [r for r in load(m) if r.get("cd_trade")] if os.path.exists(m) else []
    past = collections.defaultdict(collections.Counter)
    for r in load(g):
        if not T.blank(r) and str(r["cd_acctit"])[:3] not in ("101", "102", "103", "104", "105"):
            past[who(r.get("nm_remark"))][(T.code10(r["cd_trade"]), r.get("nm_trade"), r["cd_acctit"][:3])] += 1
    for o in L:
        n += 1; w, c = who(o["remark"]), V.core(o["remark"])
        reg = [(r["cd_trade"][-5:], r["nm_trade"]) for r in R if any(len(V.core(t)) >= 3 and V.core(t) in c for t in (r["nm_trade"], r.get("nm_krname")))]
        if reg or len(w) >= 2 and past.get(w):
            print(k, o["date"], o["no"], o["acct"][:3] + o["gubn"], o["remark"], "| 등록", reg[:4], "| 전례", past[w].most_common(3) if len(w) >= 2 else [])
print("본 줄", n)
