"""본점 12월 일반전표 외상매출금 대변(입금) 중 부서 빈 줄 → 그 거래처의 이전 부서(원장 이력이 하나일 때만). [--apply](★쓰기, 부서만). 끝에 다른 값이 그대로인지 대조."""
import sys; sys.path.insert(0, r"C:\hometax-axtax\debug_explore\역삼매입통장")
from read2 import *
W.firm_tab = Y.firm_tab
won = lambda v: int(float(v or 0)); dep = lambda r: (r.get("cd_dept") or "").strip(); z = lambda v: str(v or "").strip().zfill(10)
L = json.load(open(r"C:\hometax-axtax\debug_explore\역삼매출부서\ledger.json", encoding="utf-8"))
HI = collections.defaultdict(set)
for a in ("108", "112"):
    for r in L[a]:
        if r.get("da_date_all") and dep(r): HI[a, z(r["cd_trade"])].add((dep(r).zfill(8), r["nm_dept"]))
def todo(rows): return [r for r in rows if str(r.get("ty_gubn")) == "4" and str(r.get("cd_acctit")) in ("10800", "11200") and not dep(r)]
SKIP = {"cd_dept", "nm_dept", "gj_gubun", "__rowId", "dt_modify", "id_modify", "ty_mark", "user_id"}
snap = lambda rows: [{k: str(v) for k, v in r.items() if k not in SKIP and not k.startswith(("dt_", "id_"))} for r in rows]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(au.CDP).contexts[0]; c.set_default_timeout(10000)
    sa = W.open_slip(c); sa.bring_to_front(); q = lambda: W.show_period(sa, "1201", "1231")
    rows = q(); T = todo(rows); s0 = snap(rows); d0 = [dep(r) for r in rows]
    print("12월 줄", len(rows), "부서 빈 입금", len(T)); plan = {}
    for i, r in enumerate(rows):
        if r not in T: continue
        h = HI[str(r["cd_acctit"])[:3], z(r["cd_trade"])]; print(i, r["da_date"], r["nm_trade"], h)
        if len(h) != 1: raise SystemExit("부서 이력이 하나가 아님 — 멈춤")
        plan[i] = next(iter(h))[0]
    if "--apply" not in sys.argv: raise SystemExit("미리보기 끝")
    if len(plan) != 3 or any(str(rows[i]["da_date"]) != "20261224" for i in plan): raise SystemExit("줄 수가 다름 — 멈춤")
    for i, d in plan.items():
        Y.set_dept(sa, i, d); rows = q()
        if snap(rows) != s0 or dep(rows[i]).zfill(8) != d: sa.screenshot(path=os.path.join(H, "dept6_stop.png")); raise SystemExit(f"{i} 줄 넣은 뒤 다름 — 멈춤 부서 {dep(rows[i])!r} 줄 수 {len(rows)} 다른 값 {[(j, {k: (a.get(k), b.get(k)) for k in set(a) | set(b) if a.get(k) != b.get(k)}) for j, (a, b) in enumerate(zip(s0, snap(rows))) if a != b][:3]}")
        print(i, "넣음", rows[i]["nm_dept"], f"{time.time()-t0:.0f}초", flush=True)
    ch = [i for i, r in enumerate(rows) if dep(r) != d0[i]]
    print("재조회 부서 빈 입금", len(todo(rows)), "부서 바뀐 줄", ch == sorted(plan), "나머지 값 그대로", snap(rows) == s0)
print(f"{time.time()-t0:.0f}초")
