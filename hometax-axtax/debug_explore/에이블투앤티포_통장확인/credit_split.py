# ★쓰기: 대변나누기_계획.json 의 전표마다 미지급금 대변 빈 '사업소득 등 지급' 줄을 사람별로 나눔.
#  첫 사람 = 원래 줄(거래처 넣고 금액을 그 사람 몫으로), 다음 사람 = Insert 로 새 줄(구분4·253·거래처·금액·같은 적요).
#  새 줄 금액은 위하고가 남은 차액으로 미리 채운 값이 계산한 남은 금액과 같을 때만 진행. 전표마다 재조회 대조(사람별 금액·빈 줄 없음·차대 같음).
# 사용: python -I credit_split.py [--plan 대변나누기_계획2.json] [--only 20261002-15] [--max N]
#  사람 코드가 None 이면 거래처 칸에 이름을 쳐서 '거래처등록' 창(이름 같을 때만) → 등록(tab) (2026-12-10 11/25 9명)
import sys, json, unicodedata, calendar
sys.path.insert(0, r"C:\hometax-axtax")
sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as w
from playwright.sync_api import sync_playwright
d = r"C:\hometax-axtax\debug_explore\에이블투앤티포_통장확인\\"
P = json.load(open(d + (sys.argv[sys.argv.index("--plan") + 1] if "--plan" in sys.argv else "대변나누기_계획.json"), encoding="utf-8"))
if "--only" in sys.argv:
    o = sys.argv[sys.argv.index("--only") + 1].split("-"); P = [p for p in P if str(p["da_date"]) == o[0] and p["no_acct"] == o[1]]
if "--max" in sys.argv: P = P[:int(sys.argv[sys.argv.index("--max") + 1])]
w.FIRM = "에이블투앤티포"
amt = lambda r: int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0)
row = lambda sa, i: sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
cur = lambda sa, i, c: str(row(sa, i).get(c) or "").replace(",", "").strip()
D = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"

def show(sa, p):
    """그 전표 달 1일~전표일만 조회(1년치는 줄이 커서 Insert 뒤 그리드가 다시 읽힘, 2026-12-10). 조회 뒤 줄 수가 두 번 연속 같을 때까지 기다림(3.5초로는 1년치가 덜 올라올 때가 있음, 2026-12-10)."""
    m = str(p["da_date"])[4:6]; G = w.show_period(sa, m + "01", m + str(calendar.monthrange(2026, int(m))[1])); n = -1
    for _ in range(20):
        if len(G) == n and n > 0: return G
        n = len(G); sa.wait_for_timeout(1500)
        G = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    raise SystemExit("조회 줄 수가 멈추지 않음 — 멈춤")


def reg_edit(sa, i, old, name):
    """거래처 칸에 이름 → 새 거래처 등록 창에서 등록(tab). 창 이름이 다르면 취소하고 멈춤."""
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {i}, column: 'cd_trade'}}); g.showEditor(); }}"); sa.wait_for_timeout(600)
    v = sa.evaluate("() => { const e = document.activeElement; return e.tagName === 'INPUT' ? e.value : null; }")
    if str(v or "").strip() != str(old):
        sa.evaluate("() => Grids.getActiveGrid().cancel()"); raise SystemExit(f"{i}번 줄 거래처 편집칸 값 다름 — 멈춤")
    sa.evaluate("() => document.activeElement.select()"); sa.keyboard.press("Backspace")
    sa.keyboard.insert_text(name); sa.wait_for_timeout(1500); sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
    t = sa.locator(D).all_inner_texts()
    if not (len(t) == 1 and "거래처등록" in t[0] and t[0].split("거래처명")[-1].split("취소")[0].strip() == name):
        if t: sa.locator(D).get_by_role("button", name="취소(esc)").click()
        sa.evaluate("()=>{try{Grids.getActiveGrid().cancel()}catch(e){}}"); raise SystemExit(f"{name} 등록 창이 예상과 다름 {[x[:80] for x in t]} — 멈춤")
    sa.locator(D).get_by_role("button", name="등록(tab)").click(); sa.wait_for_timeout(2500)
    if sa.locator(D).count(): raise SystemExit(f"{name} 등록 뒤 창 {sa.locator(D).all_inner_texts()} — 멈춤")


def slip(G, p):
    return [g for g in G if g.get("da_date") == p["da_date"] and str(g.get("no_acct")) == p["no_acct"]]

def check(G, p):
    """사람별 대변 줄(코드 있으면 코드·금액, 새로 등록한 사람은 이름·금액)이 계획과 딱 맞고, 빈 거래처 없고, 차대 같은지."""
    S = slip(G, p)
    rows = [(str(g.get("cd_trade") or "").strip(), unicodedata.normalize("NFKC", str(g.get("nm_trade") or "")).replace(" ", "").upper(), amt(g))
            for g in S if g["cd_acctit"] == "25300" and str(g["ty_gubn"]) == "4"]
    same = all(r[0] for r in rows) and len(rows) == len(p["people"])
    for n, c, v in p["people"]:
        hit = [r for r in rows if r[2] == v and (r[0] == c if c else r[1] == n)]
        if not hit: same = False; break
        rows.remove(hit[0])
    dr = sum(amt(g) for g in S if str(g["ty_gubn"]) in "13"); cr = sum(amt(g) for g in S if str(g["ty_gubn"]) in "24")
    return same and dr == cr, same, dr == cr


with sync_playwright() as pw:
    c = pw.chromium.connect_over_cdp(w.CDP).contexts[0]
    sa = w.open_slip(c)
    for p in P:
        tag = f"{p['da_date']}-{p['no_acct']}"
        G = show(sa, p)
        h = [i for i, g in enumerate(G) if g.get("da_date") == p["da_date"] and str(g.get("no_acct")) == p["no_acct"] and g["cd_acctit"] == "25300"
             and str(g["ty_gubn"]) == "4" and not str(g.get("cd_trade") or "").strip() and g.get("nm_remark") == p["remark"] and amt(g) == p["amt"]]
        ppl = p["people"]; resume = False
        if not h:   # 첫 사람만 고치고 멈췄던 전표 이어 하기: 첫 사람 줄이 있고 그 전표 대변 미지급금이 그 줄 하나뿐일 때
            h = [i for i, g in enumerate(G) if g.get("da_date") == p["da_date"] and str(g.get("no_acct")) == p["no_acct"] and g["cd_acctit"] == "25300"
                 and str(g["ty_gubn"]) == "4" and str(g.get("cd_trade") or "").strip() == ppl[0][1] and amt(g) == ppl[0][2] and g.get("nm_remark") == p["remark"]]
            n253 = sum(1 for g in slip(G, p) if g["cd_acctit"] == "25300" and str(g["ty_gubn"]) == "4")
            resume = len(h) == 1 and n253 == 1
            if not resume: h = []
        if len(h) != 1: print(tag, f"맞는 줄 {len(h)}개 — 건너뜀"); continue
        i = h[0]
        if not resume:
            w.edit(sa, i, "cd_trade", "", ppl[0][1])
            if len(ppl) > 1: w.edit(sa, i, "mn_bungae2", str(p["amt"]), ppl[0][2])
        else: print(tag, "첫 사람 줄 이미 고침 — 이어서 줄 넣기")
        left = p["amt"] - ppl[0][2]
        for n, code, v in ppl[1:]:
            sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {i}, column: 'cd_acctit'}}); g.setFocus(); }}"); sa.wait_for_timeout(800)
            sa.keyboard.press("Insert"); sa.wait_for_timeout(1500)
            if not [j for j, r in enumerate(sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")) if r.get("lineInsert") == "1"] and not sa.locator(D).count():
                sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {i}, column: 'nm_remark'}}); g.setFocus(); }}"); sa.wait_for_timeout(1000)
                sa.keyboard.press("Insert"); sa.wait_for_timeout(2000)
            if sa.locator(D).count(): raise SystemExit(f"{tag} Insert 뒤 창 {sa.locator(D).all_inner_texts()} — 멈춤")
            g = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
            new = [j for j, r in enumerate(g) if r.get("lineInsert") == "1"]
            if new != [i] or str(g[i].get("no_acct")) != p["no_acct"]: raise SystemExit(f"{tag} 새 줄 위치 {new} — 멈춤")
            for col, val in (("ty_gubn", "4"), ("cd_acctit", "253"), ("cd_trade", code), ("mn_bungae2", v), ("nm_remark", p["remark"])):
                old = cur(sa, i, col)
                if col == "mn_bungae2":
                    if old != str(left): raise SystemExit(f"{tag} 새 줄 미리 채운 금액이 남은 금액과 다름 — 멈춤")
                    if old == str(v): continue
                elif col == "cd_acctit" and old == "25300": continue
                elif col in ("cd_trade", "nm_remark", "ty_gubn") and old == str(val): continue
                if col == "cd_trade" and val is None: reg_edit(sa, i, old, n); continue
                w.edit(sa, i, col, old, val)
            left -= v
        sa.wait_for_timeout(1500)
        G2 = show(sa, p)
        ok, a, b = check(G2, p)
        print(tag, f"{len(ppl)}명", "재조회 같음" if ok else f"★다름 (사람별 {a}, 차대 {b})")
        if not ok: raise SystemExit("멈춤")
