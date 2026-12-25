r"""매입매출전표(SABK0103) 분개 비용 계정 1줄 고치기 (★--apply 쓰기, 2026-12-25 계정 오류 의심 4건). 피티솔루션 card_acct_fix.py 방식.
  python -I acct_fix.py 회사            미리보기(읽기만)
  python -I acct_fix.py 회사 --apply    TODO 줄만 고치고 재조회 대조(계정 말고 금액·거래처·전표 수·위 표가 그대로인지까지)
LOOK 은 읽기만 — 대진메탈 7/31 은 부가세 예정신고가 끝난 기간이라 사용자 확인 전에는 안 고침."""
import sys, json, os
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
L.YEAR = 2026
JOBS = {  # 회사: ({(일자, 번호): (옛 계정, 새 계정, 이름)}, [읽기만])
    "에스에스피파트너스": ({("20261014", "50002"): ("85000", "83300", "광고선전비"), ("20261204", "50001"): ("85000", "83100", "지급수수료")}, [("20261014", "50001"), ("20261014", "50003")]),
    "큐플러스매니지먼트": ({("20261015", "50003"): ("84900", "82400", "운반비")}, []),
    "대진메탈": ({}, [("20260731", "50009"), ("20260930", "50018")]),
}
W.FIRM = sys.argv[1]; APPLY = "--apply" in sys.argv
TODO, LOOK = JOBS[W.FIRM]
n = lambda v: int(float(v or 0))


def spot(sa, k):   # k번째 표(0 위·1 아래) 첫 줄
    b = sa.evaluate("() => [...document.querySelectorAll('canvas')].filter(e => e.offsetParent).map(e => { const r = e.getBoundingClientRect(); return [r.x, r.y]; }).sort((a, b) => a[1] - b[1])")
    if len(b) != 2: raise SystemExit(f"표 {len(b)}개 — 멈춤")
    return b[k][0] + 240, b[k][1] + 41


def low_of(sa, rows, k):
    i = [j for j, r in enumerate(rows) if (str(r.get("da_date")), str(n(r.get("no_acct")))) == k]
    if len(i) != 1: raise SystemExit(f"{k} 위 표 줄 {len(i)}개 — 멈춤")
    sa.mouse.click(*spot(sa, 0)); sa.wait_for_timeout(800)
    if not sa.evaluate("() => Grids.getActiveGrid().getColumns().some(c => c.name === 'nm_good')"): raise SystemExit("위 표가 활성이 아님 — 멈춤")
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {i[0]}, column: 'nm_trade'}}); }}"); sa.wait_for_timeout(1800)
    sa.mouse.click(*spot(sa, 1)); sa.wait_for_timeout(900)
    low = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    real = [r for r in low if r.get("no_acct")]
    if not real or any((str(r["da_date"]), str(r["no_acct"])) != k for r in real): raise SystemExit(f"{k}: 아래 표가 그 전표 분개가 아님 — 멈춤")
    return low


fmt = lambda low: [(str(r["cd_acctit"]), n(r.get("mn_bungae1")), n(r.get("mn_bungae2")), str(r.get("cd_trade")), str(r.get("nm_remark"))) for r in low if r.get("no_acct")]
KEEP = ("sq_acttax1", "da_date", "no_acct", "ty_mth2", "nm_trade", "nm_good", "mn_mnam", "mn_vat", "mn_sum")
head = lambda rows: sorted(tuple(str(r.get(x)) for x in KEEP) for r in rows if r.get("no_acct"))
show = lambda k, r, low: print(k, r["nm_trade"], "|", str(r["nm_good"])[:40], "|", ", ".join(f"{'차' if n(x.get('mn_bungae1')) else '대'} {x['cd_acctit']} {x['nm_acctit']}" for x in low if x.get("no_acct")), flush=True)
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    if [x for x in c.pages if "smarta.wehago.com" in x.url and W.FIRM in x.title()]: raise SystemExit("그 회사 탭이 이미 열려 있음(다른 세션·사람 것일 수 있음) — 멈춤")
    sa, new = W.firm_tab(c, "account")
    if not new: raise SystemExit("새로 연 탭이 아님 — 멈춤")
    if W.FIRM not in sa.title(): raise SystemExit("탭 제목이 그 회사가 아님 — 멈춤")
    try:
        if "SABK0103" not in sa.url:
            sa.locator("a#menu_2").first.click(); sa.wait_for_timeout(1000)
            sa.locator("a#SABK0102").filter(visible=True).first.click(); sa.wait_for_timeout(5000)
            sa.evaluate("() => { location.hash = location.hash.replace(/SABK\\d{4}/, 'SABK0103'); }"); sa.wait_for_timeout(6000)
            L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1200)
        log = {}
        for m in sorted({int(k[0][4:6]) for k in [*TODO, *LOOK]}):
            rows, _ = L.query(sa, m); h0 = head(rows); want = {}
            at = lambda k: next(r for r in rows if (str(r["da_date"]), str(n(r["no_acct"]))) == k)
            for k in [k for k in LOOK if int(k[0][4:6]) == m]: show(k, at(k), low_of(sa, rows, k))
            for k, (old, neu, nm) in TODO.items():
                if int(k[0][4:6]) != m: continue
                low = low_of(sa, rows, k); show(k, at(k), low); b = fmt(low); log["/".join(k)] = b
                ix = [i for i, r in enumerate(low) if r.get("no_acct") and str(r.get("cd_acctit")) == old]
                if not ix and any(x[0] == neu for x in b): print("   이미", neu); continue
                if len(ix) != 1: raise SystemExit(f"{k} {old} 줄 {len(ix)}개 — 멈춤")
                want[k] = [((neu if x[0] == old else x[0]),) + x[1:] for x in b]
                print(f"   고칠 것: {old} → {neu} {nm}")
                if APPLY:
                    W.edit(sa, ix[0], "cd_acctit", old, neu[:3])
                    got = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({ix[0]})")
                    if str(got.get("cd_acctit")) != neu: raise SystemExit(f"계정 칸이 {got.get('cd_acctit')} — 멈춤")
                    sa.keyboard.press("ArrowUp"); sa.wait_for_timeout(1800)
            if APPLY and want:
                rows, _ = L.query(sa, m)
                for k in want:
                    now = fmt(low_of(sa, rows, k)); print("재조회", k, "같음" if now == want[k] else f"★다름 {[x[0] for x in now]}", flush=True)
                print(f"{m}월 위 표(공급가·부가세·유형) 그대로:", head(rows) == h0, len(h0), "줄")
        if APPLY: json.dump(log, open(os.path.join(os.path.dirname(os.path.abspath(__file__)), f"고치기전_{W.FIRM}.json"), "w", encoding="utf-8"), ensure_ascii=False)
    finally:
        if new: sa.close()
