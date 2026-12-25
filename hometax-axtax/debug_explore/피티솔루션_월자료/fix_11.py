r"""피티솔루션 2026-11 자료 — 기존 일반전표 고치기 (★쓰기, 일회용). python -I fix_11.py MMDD:전표 …  (전표마다 재조회, 다르면 멈춤)
줄 = (구분, 계정, 거래처코드(앞0 뗌), 금액, 적요). 단계: ('e',줄찾기계정,칸,새값) 고치기 / ('i',구분,계정,거래처,금액) 예금 줄 바로 아래 끼우기.
끼울 때 위하고가 차액을 미리 채우므로 금액은 차액 = 끼울 금액이 되게 단계로 나눔."""
import sys, os, time
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
W.FIRM = "피티솔루션"
T = "cd_trade"; A = "cd_acctit"; D = "mn_bungae1"; C = "mn_bungae2"; R = "nm_remark"
JOB = {
 "1130:11": [("e", "25300", A, "25100"), ("e", "25100", T, "134")],
 "1130:25": [("e", "25300", A, "61200")],
 "1130:24": [("e", "25300", A, "61200"), ("e", "61200", D, 9000), ("i", "3", "62200", "", 51858)],
 "1109:1": [("e", "13100", A, "81100")],
 "1204:2": [("e", "13100", A, "13400")],
 "1105:1": [("e", "62100", R, "26.11.9-28.5.9")],
 "1112:2": [("e", "62100", R, "26.10.26-27.3.31")],
 "1117:3": [("e", "62100", R, "26.11.18-27.11.18")],
 "1124:1": [("e", "62100", R, "26.12.1-36.11.30")],
 "1102:3": [("e", "10500", T, "3103"), ("e", "90100", T, "3103"), ("e", "90100", C, 968176), ("i", "3", "13600", "1923", 137460),
            ("e", "90100", C, 981916), ("i", "3", "13600", "1924", 13740)],
 "1112:1": [("e", "10500", T, "3730"), ("e", "10500", C, 402906812), ("i", "3", "13600", "1923", 412730), ("e", "10500", C, 402948082),
            ("i", "3", "13600", "1924", 41270), ("e", "10500", C, 400000000), ("i", "4", "90100", "3730", 2948082)],
}
JOB.update({k: [("e", "81200", A, "81100")] for k in ("1023:4", "1023:5", "1024:1", "1024:2", "1024:3")})   # 야유회 택시비
nz = lambda v: str(v or "").strip().lstrip("0")
row = lambda sa, i: sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
def tup(r): return (str(r["ty_gubn"]), str(r[A]), nz(r[T]), int(r[D] or 0) + int(r[C] or 0), str(r[R] or "").strip())
def setv(sa, i, col, val):
    cur = str(row(sa, i).get(col) or "").strip()
    if col in (D, C): cur = "" if cur in ("", "0") else cur
    if (nz(cur) if col == T else cur) == str(val): return
    W.edit(sa, i, col, cur, str(val)[:3] if col == A else val)
    got = str(row(sa, i).get(col) or "").strip()
    if (nz(got) if col == T else got) != str(val): raise W.Stop(f"{col} 넣은 값이 {got!r} — {val} 아님")
def do(sa, k):
    md, no = k.split(":")
    def load(q=True):   # q=False: 조회 없이 화면 그리드 값(고치기 단계 사이)
        G = W.show_period(sa, md, md) if q else sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)"); return G, [i for i, g in enumerate(G) if g.get("da_date") and str(g["no_acct"]) == no]
    G, ix = load(); want = [tup(G[i]) for i in ix]; name = {"전": want[:]}
    if not ix or any(x[0] == "i" for x in JOB[k]) and G[ix[0]][A] != "10300": raise W.Stop("첫 줄이 예금이 아님")
    bank_remark = str(G[ix[0]][R] or "").strip()
    prev = "e"
    for st in JOB[k]:
        G, ix = load("i" in (st[0], prev)); prev = st[0]
        if sorted(tup(G[i]) for i in ix) != sorted(want): raise W.Stop(f"{k} 단계 전 모양 다름 {[tup(G[i]) for i in ix]} / {want}")
        if st[0] == "e":
            _, ac, col, val = st; m = [i for i in ix if G[i][A] == ac]
            if len(m) != 1: raise W.Stop(f"{ac} 줄 {len(m)}개")
            j = want.index(tup(G[m[0]])); w = list(want[j]); w[{A: 1, T: 2, D: 3, C: 3, R: 4}[col]] = val; want[j] = tuple(w)
            setv(sa, m[0], col, val)
        else:
            _, gb, ac, tr, am = st; at = ix[0] + 1
            sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {at}, column: 'cd_acctit'}}); g.setFocus(); }}"); sa.wait_for_timeout(700)
            sa.keyboard.press("Insert"); sa.wait_for_timeout(1200)
            N = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
            if [i for i, r in enumerate(N) if r.get("lineInsert") == "1"] != [at] or str(N[at]["no_acct"]) != no: raise W.Stop("새 줄 위치 이상(저장 전)")
            col = D if gb == "3" else C
            setv(sa, at, "ty_gubn", gb); setv(sa, at, A, ac); setv(sa, at, T, tr)
            cur = str(row(sa, at).get(col) or "").replace(",", "")
            if cur not in ("", "0", str(am)): raise W.Stop("새 줄에 미리 채워진 금액이 다름(저장 전)")
            W.edit(sa, at, col, "" if cur == "0" else cur, am)
            setv(sa, at, R, bank_remark); want.append((gb, ac, tr, am, bank_remark))
        sa.wait_for_timeout(500)
    G, ix = load(); got = [tup(G[i]) for i in ix]
    s = lambda g: sum(x[3] for x in got if x[0] == g)
    if sorted(got) != sorted(want) or s("3") != s("4"): raise W.Stop(f"{k} 재조회 다름 {got}")
    print(k, "재조회 같음 · 차대 같음 · 줄", len(got), flush=True)
if __name__ == "__main__":
    t = time.time()
    with sync_playwright() as p:
        sa = W.open_slip(p.chromium.connect_over_cdp(W.CDP).contexts[0]); sa.bring_to_front()
        for k in sys.argv[1:]:
            try: do(sa, k)
            except W.Stop as e: print("멈춤", k, e); sys.exit(1)
    print(round(time.time() - t), "초")
