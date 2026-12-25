r"""매입매출전표(SABK0103) 카드 분개 비용 계정 → 81100 (★--apply 쓰기, 2026-12-23 피티솔루션 야유회 4건). 케이엔태경 sabk_fix.py 방식, 조회는 처음·끝 한 번씩."""
import sys
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
W.FIRM = "피티솔루션"; L.YEAR = 2026
TODO = {("20261023", "50014"): "61100", ("20261023", "50015"): "61100", ("20261024", "50004"): "61100", ("20261024", "50005"): "83100"}
LOOK = [("20261023", "50006"), ("20261023", "50013"), ("20261024", "50001"), ("20261024", "50002"), ("20261024", "50003")]   # 읽기만
def spot(sa, n):   # n번째 표(0 위·1 아래) 첫 줄 — 화면 배율마다 달라 canvas 위치로 구함
    b = sa.evaluate("() => [...document.querySelectorAll('canvas')].filter(e => e.offsetParent).map(e => { const r = e.getBoundingClientRect(); return [r.x, r.y]; }).sort((a, b) => a[1] - b[1])")
    if len(b) != 2: raise SystemExit(f"표 {len(b)}개")
    return b[n][0] + 240, b[n][1] + 41
def low_of(sa, rows, k):
    i = [n for n, r in enumerate(rows) if (str(r.get("da_date")), str(int(r.get("no_acct")))) == k]
    if len(i) != 1: raise SystemExit(f"{k} 위 표 줄 {len(i)}개")
    sa.mouse.click(*spot(sa, 0)); sa.wait_for_timeout(800)
    if not sa.evaluate("() => Grids.getActiveGrid().getColumns().some(c => c.name === 'nm_good')"): raise SystemExit("위 표가 활성이 아님")
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {i[0]}, column: 'nm_trade'}}); }}"); sa.wait_for_timeout(1800)
    sa.mouse.click(*spot(sa, 1)); sa.wait_for_timeout(900)
    low = [r for r in sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")]
    real = [r for r in low if r.get("no_acct")]
    if not real or any((str(r["da_date"]), str(r["no_acct"])) != k for r in real): raise SystemExit(f"{k}: 아래 표가 그 전표 분개가 아님")
    return low
fmt = lambda low: [(r["cd_acctit"], int(r.get("mn_bungae1") or 0), int(r.get("mn_bungae2") or 0), str(r.get("cd_trade"))) for r in low if r.get("no_acct")]
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    if "SABK0103" not in sa.url:
        sa.evaluate("() => { const h = location.hash, q = h.indexOf('?'); location.hash = '#/smarta/account/SABK0103' + (q >= 0 ? h.slice(q) : ''); }"); sa.wait_for_timeout(7000)
        L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1200)
    try:
        rows, _ = L.query(sa, 10); n0 = len(rows); want = {}
        for k, old in TODO.items():
            low = low_of(sa, rows, k); ix = [i for i, r in enumerate(low) if str(r.get("cd_acctit")) == old]
            b = fmt(low); want[k] = [("81100" if x[0] == old else x[0],) + x[1:] for x in b]
            if not ix and any(x[0] == "81100" for x in b): print(k, "이미 81100"); continue
            if len(ix) != 1: raise SystemExit(f"{k} {old} 줄 {len(ix)}개")
            print(k, f"{old} → 81100", flush=True)
            if "--apply" in sys.argv:
                W.edit(sa, ix[0], "cd_acctit", old, "811")
                if str(sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({ix[0]})").get("cd_acctit")) != "81100": raise SystemExit("계정 칸이 81100 아님")
                sa.keyboard.press("ArrowUp"); sa.wait_for_timeout(1800)
        rows, _ = L.query(sa, 10)
        if "--apply" in sys.argv:
            for k in TODO: print(k, "재조회", "같음" if fmt(low_of(sa, rows, k)) == want[k] else "★다름", flush=True)
            print("10월 전표 수", n0, "→", len(rows))
        else:
            for k in LOOK: print("읽기", k, [x[0] for x in fmt(low_of(sa, rows, k))])
    finally:
        sa.evaluate("() => { location.hash = location.hash.replace(/SABK\\d{4}/, 'SABK0102'); }")
