r"""상여(80300)·82300 이 섞인 달의 연구원 급여 분개 (★쓰기, 2026-12-23 12월분). python -I bonus_month_fix.py 회사 급여항목.json MMDD [--apply]
기준(피티 7월로 증명): 80900 = 연구원별 지급액계(상여 포함), 80300 = 직원 상여(피티만, 도화기술은 80200 에 포함), 80200 = 나머지. 줄은 안 지움."""
import sys, os, json, time
sys.path.insert(0, r"C:\hometax-axtax"); sys.path.insert(0, r"C:\hometax-axtax\debug_explore\피티솔루션_월자료"); sys.stdout.reconfigure(encoding="utf-8")
import fix_11 as F
from playwright.sync_api import sync_playwright
W = F.W; firm, items, md = sys.argv[1:4]; W.FIRM = firm
KEEP = firm == "피티솔루션"; CREDIT = "26200" if KEEP else "25300"
pay = json.load(open(items, encoding="utf-8")); codes = W.FIRMS[firm][2]
res = {codes[n].lstrip("0"): x["지급액계"] for n, x in pay.items() if x.get("연구개발비")}
tot = sum(x["지급액계"] for x in pay.values()); bonus = sum(int(x.get("상여") or 0) for x in pay.values() if not x.get("연구개발비")) if KEEP else 0
with sync_playwright() as p:
    sa = W.open_slip(p.chromium.connect_over_cdp(W.CDP).contexts[0]); sa.bring_to_front()
    def load():
        G = W.show_period(sa, md, md); no = {g["no_acct"] for g in G if str(g.get("nm_remark") or "").strip() == W.REMARK}
        if len(no) != 1: raise SystemExit(f"급여 전표 {no}")
        return G, [i for i, g in enumerate(G) if g.get("da_date") and g["no_acct"] in no]
    def final(G, ix):
        t = [F.tup(G[i]) for i in ix]; db = [x for x in t if x[0] == "3"]; s = lambda a: sum(x[3] for x in db if x[1] == a)
        ok = (sorted((x[2], x[3]) for x in db if x[1] == "80900") == sorted(res.items()) and s("80300") == bonus and s("80200") == tot - bonus - sum(res.values())
              and {x[1] for x in db} <= {"80200", "80300", "80900"} and sum(x[3] for x in db) == sum(x[3] for x in t if x[0] == "4") == tot
              and [x[1] for x in t if x[0] == "4" and x[1] != "25400"] == [CREDIT])
        return ok
    G, ix = load()
    if final(G, ix): print("이미 같음"); sys.exit()
    db = [i for i in ix if str(G[i]["ty_gubn"]) == "3"]; amt = lambda i: int(G[i][F.D] or 0)
    if sum(map(amt, db)) != tot: raise SystemExit("전표 합 ≠ 급여대장")
    keep = [i for i in db if KEEP and G[i][F.A] == "80300"]
    if sum(map(amt, keep)) != bonus: raise SystemExit("80300 ≠ 직원 상여")
    A = next(i for i in db if G[i][F.A] == "80200"); pool = sorted((i for i in db if i != A and i not in keep), key=lambda i: G[i][F.A] == "80200")
    R = dict(zip(pool, res.items())); rest = pool[len(res):]; todo = []
    for i, (c, a) in R.items(): todo += [(i, F.A, "80900"), (i, F.T, c), (i, F.D, a)]
    todo += [(i, F.A, "80200") for i in rest]
    first = tot - bonus - sum(res.values()) - sum(map(amt, rest))
    if first <= 0: raise SystemExit("첫 80200 줄 금액 부족")
    todo += [(A, F.D, first)] + [(i, F.A, CREDIT) for i in ix if str(G[i]["ty_gubn"]) == "4" and G[i][F.A] in ("10300", "26200", "25300")]
    todo = [(i, c, v) for i, c, v in todo if (F.nz(G[i][c]) if c == F.T else str(G[i][c] or 0)) != str(v)]
    for i, c, v in todo: print(f"  {i}번 줄 {c}: {G[i][c] if c not in (F.D,) else W.d(amt(i))} → {v if c != F.D else W.d(v)}")
    if "--apply" not in sys.argv: print("미리보기 끝", len(todo), "칸"); sys.exit()
    t = time.time()
    for i, c, v in todo: F.setv(sa, i, c, v)
    G, ix = load(); print("재조회", "같음 · 차대 같음" if final(G, ix) else f"★다름 {[F.tup(G[i]) for i in ix]}", round(time.time() - t), "초")
