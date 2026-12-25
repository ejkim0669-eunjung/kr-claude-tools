# 매입매출전표 51.과세 → 54.불공(4.면세사업) 여러 건 (화면지도 22-9). 2026-12-24 정희농산 3건.
#   python -I bulgong.py 회사 MMDD-전표번호,...            : 읽기만(수정 전 분개·같은 거래처 앞 불공 사유) → 전_회사.json
#   python -I bulgong.py 회사 MMDD-전표번호,... --apply    : ★쓰기. 한 건씩 고치고 재조회 대조, 다르면 그 자리에서 멈춤
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W, ilove_slip_axtax as L
sys.stdout.reconfigure(encoding="utf-8")
FIRM, KEYS, APPLY = sys.argv[1], sys.argv[2].split(","), "--apply" in sys.argv
W.FIRM = FIRM; L.YEAR = 2026
HERE = os.path.dirname(os.path.abspath(__file__)); PRE = os.path.join(HERE, f"전_{FIRM}.json")
DL = ".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
won = lambda v: int(float(v or 0))
line = lambda l: (int(l["ty_gubn"]), l["cd_acctit"], l.get("cd_trade"), (l.get("nm_remark") or "").strip(), won(l.get("mn_bungae1")), won(l.get("mn_bungae2")))


def stop(m): raise SystemExit(m + " — 멈춤")


def lines(sa, sq):
    i = L.row_index(sa, sq)
    for _ in range(2):
        try:
            with sa.expect_response(lambda x: f"/smarta/sabk0103/{sq}/" in x.url and x.request.method == "GET", timeout=6000) as rr:
                sa.evaluate(f"() => Grids.getActiveGrid().setCurrent({{dataRow: {i}, column: 'nm_trade'}})")
            b = json.loads(rr.value.body()); return b["resultData"] if isinstance(b, dict) else b
        except Exception:
            sa.evaluate(f"() => Grids.getActiveGrid().setCurrent({{dataRow: {0 if i else 1}, column: 'nm_trade'}})"); sa.wait_for_timeout(1200)
    stop("분개를 못 읽음")


def find(rows, key):
    h = [r for r in rows if str(r["da_date"]) == "2026" + key[:4] and str(int(r["no_acct"])) == key[5:]]
    return h[0] if len(h) == 1 else stop(f"{key} 줄 {len(h)}개")


def expect(pre):
    """불공 뒤 기대 분개: 비용 한 줄(부가세 포함) + 원래 대변."""
    ls = [line(l) for l in pre["lines"]]
    cost = [l for l in ls if l[0] == 3 and l[1] != "13500"]; vat = [l for l in ls if l[0] == 3 and l[1] == "13500"]; cr = [l for l in ls if l[0] == 4]
    if (len(cost), len(vat), len(cr)) != (1, 1, 1) or cost[0][4] + vat[0][4] != cr[0][5]: stop("분개 모양이 비용1·부가세1·대변1 이 아님")
    c = cost[0]; return [(3, c[1], c[2], c[3], cr[0][5], 0), cr[0]]


def grid_low(sa):
    b = sa.evaluate("()=>[...document.querySelectorAll('canvas')].map(e=>{const b=e.getBoundingClientRect();return [b.x,b.y,b.width,b.height]}).filter(b=>b[2]>500&&b[3]>100).sort((a,b)=>a[1]-b[1]).pop()")
    sa.mouse.click(b[0] + b[2] * 0.47, b[1] + 40); sa.wait_for_timeout(1500)
    return sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")


def change(sa, key, pre):
    sq, want = str(pre["row"]["sq_acttax1"]), expect(pre)
    L.query(sa, int(key[:2])); i = L.row_index(sa, sq)
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {i}, column: 'ty_mth2'}}); }}"); sa.wait_for_timeout(1500)
    r = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
    if str(r["ty_mth2"]) != "51" or str(r["sq_acttax1"]) != sq: stop("대상 줄이 51 아님")
    sa.evaluate("() => Grids.getActiveGrid().showEditor()"); sa.wait_for_timeout(800)
    if sa.evaluate("() => { const e = document.activeElement; return e.tagName === 'INPUT' && e.type !== 'password' ? e.value : null; }") != "51": stop("편집칸이 51 아님")
    sa.evaluate("() => document.activeElement.select()"); sa.keyboard.press("Backspace"); sa.keyboard.insert_text("54"); sa.wait_for_timeout(1200)
    sa.keyboard.press("Enter"); sa.wait_for_timeout(2000)
    d = sa.locator(DL).filter(has_text="불공제사유선택"); it = d.get_by_text("4.면세사업", exact=False)
    if d.count() != 1 or it.count() != 1: stop("불공제사유 창/항목이 예상과 다름")
    it.click(); sa.wait_for_timeout(600); d.locator("button", has_text="선택").first.click(); sa.wait_for_timeout(2500)
    rs = grid_low(sa)
    if len(rs) != 2 or won(rs[0].get("mn_bungae1")) != want[0][4] or str(rs[0].get("no_acct")) != key[5:] or rs[1].get("cd_acctit"): stop("새 분개가 차변 한 줄 + 빈 줄이 아님")
    if rs[0]["cd_acctit"] != want[0][1]: W.edit(sa, 0, "cd_acctit", rs[0]["cd_acctit"], want[0][1][:3])
    if sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRow(0)")["cd_acctit"] != want[0][1]: stop("차변 계정 안 바뀜")
    sa.evaluate("() => { const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({dataRow: 1, column: 'ty_gubn'}); }"); sa.wait_for_timeout(800)
    sa.keyboard.type("4", delay=120); sa.wait_for_timeout(1200); sa.keyboard.press("Enter"); sa.wait_for_timeout(1500)
    cur = sa.evaluate("() => { const x = Grids.getActiveGrid().getCurrent(); return [x.dataRow, x.column || x.fieldName]; }")
    if cur != [1, "cd_acctit"]: stop(f"계정 칸이 아님 {cur}")
    sa.keyboard.type(want[1][1][:3], delay=120); sa.wait_for_timeout(1500); sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
    rows, _ = L.query(sa, int(key[:2])); r = find(rows, key); got = [line(l) for l in lines(sa, sq)]
    ok = str(r["ty_mth2"]) == "54" and str(r.get("cd_notdedct")) == "4" and got == want and all(r[k] == pre["row"][k] for k in ("mn_mnam", "mn_vat", "mn_sum", "cd_trade", "nm_good"))
    print(key, "재조회", "통과" if ok else "다름", [g[:4] for g in got], flush=True)
    if not ok: sa.screenshot(path=os.path.join(HERE, f"다름_{key}.png")); stop("재조회 결과가 기대와 다름")


with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    if any("SABK0103" in x.url for x in c.pages): sa, _ = W.firm_tab(c, "account"); sa.bring_to_front()
    else:
        sa = W.open_slip(c); sa.bring_to_front()
        sa.evaluate("() => { location.hash = location.hash.replace(/SABK\\d{4}/, 'SABK0103'); }"); sa.wait_for_timeout(7000)
        L.cancel_cfg(sa); sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    if "SABK0103" not in sa.url: stop("매입매출전표 아님")
    # ★쓰기: 57.카과 → 58.카면 한 건 (유형 → 신용카드사 창에 원래 카드 → 차변 계정 → 대변 → 대변 거래처 10자리). 먼저 11월 전체를 백업
    k = KEYS[0]; pre = json.load(open(PRE, encoding="utf-8"))[k]; sq = str(pre["row"]["sq_acttax1"])
    rows, _ = L.query(sa, 11); r = find(rows, k)
    if not os.path.exists("11월_수정전.json"): json.dump(rows, open("11월_수정전.json", "w", encoding="utf-8"), ensure_ascii=False, default=str)
    if str(r["ty_mth2"]) != "57" or [line(l) for l in lines(sa, sq)] != [line(l) for l in pre["lines"]]: stop("미리보기 때와 다름")
    i = L.row_index(sa, sq)
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {i}, column: 'ty_mth2'}}); }}"); sa.wait_for_timeout(1500)
    x = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
    if str(x["ty_mth2"]) != "57" or str(x["sq_acttax1"]) != sq: stop("대상 줄 아님")
    sa.evaluate("() => Grids.getActiveGrid().showEditor()"); sa.wait_for_timeout(800)
    if sa.evaluate("() => { const e = document.activeElement; return e.tagName === 'INPUT' && e.type !== 'password' ? e.value : null; }") != "57": stop("편집칸이 57 아님")
    sa.evaluate("() => document.activeElement.select()"); sa.keyboard.press("Backspace"); sa.keyboard.insert_text("58"); sa.wait_for_timeout(1200)
    sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
    d = sa.locator(DL).filter(has_text="신용카드사"); cc = pre["row"]["cd_ctrade"].lstrip("0")
    if d.count() != 1: stop("신용카드사 창이 안 뜸")
    d.locator(".fake_inputbox:visible").first.click(timeout=5000); sa.wait_for_timeout(800); sa.keyboard.type(cc, delay=150); sa.wait_for_timeout(1500)
    if sa.evaluate("()=>document.activeElement.value") != cc: stop("카드 칸 아님")
    sa.keyboard.press("Enter"); sa.wait_for_timeout(2500); sa.screenshot(path=f"카드_{k}.png")
    sa.locator("button:visible", has_text="확인(enter)").first.click(timeout=5000); sa.wait_for_timeout(1500)
    if "국민은행" not in d.inner_text(): stop("카드 선택 안 됨")
    d.locator("button:visible").filter(has_text="확인").last.click(timeout=5000); sa.wait_for_timeout(3000)
    if sa.locator(DL).count(): stop("창이 남음")
    want = expect(pre); won_sum = won(pre['row']['mn_sum'])
    G = lambda n: sa.evaluate("(n) => Grids.getActiveGrid().getDataProvider().getJsonRow(n)", n)
    rs = grid_low(sa)
    if len(rs) != 2 or str(rs[0]["no_acct"]) != k[5:] or won(rs[0]["mn_bungae1"]) != won_sum or rs[1].get("cd_acctit"): stop(f"새 분개 모양이 예상과 다름 {len(rs)}")
    if rs[0]["cd_acctit"] != want[0][1]: W.edit(sa, 0, "cd_acctit", rs[0]["cd_acctit"], want[0][1][:3])
    if G(0)["cd_acctit"] != want[0][1]: stop("차변 계정 안 바뀜")
    sa.evaluate("() => { const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({dataRow: 1, column: 'ty_gubn'}); }"); sa.wait_for_timeout(800)
    sa.keyboard.type("4", delay=120); sa.wait_for_timeout(1200); sa.keyboard.press("Enter"); sa.wait_for_timeout(1500)
    cur = sa.evaluate("() => { const x = Grids.getActiveGrid().getCurrent(); return [x.dataRow, x.column || x.fieldName]; }")
    if cur != [1, "cd_acctit"]: stop(f"계정 칸이 아님 {cur}")
    sa.keyboard.type(want[1][1][:3], delay=120); sa.wait_for_timeout(1500); sa.keyboard.press("Enter"); sa.wait_for_timeout(2500)
    rows, _ = L.query(sa, 11); find(rows, k); now = lines(sa, sq); rs = grid_low(sa)
    if [line(l) for l in now][0] != want[0] or line(now[1])[:2] != want[1][:2] or str(rs[0]["no_acct"]) != k[5:] or str(rs[1]["no_acct"]) != k[5:] or rs[1]["cd_acctit"] != want[1][1]: stop("아래 표가 그 전표가 아님")
    if now[1]["cd_trade"] != want[1][2]: W.edit(sa, 1, "cd_trade", now[1]["cd_trade"], want[1][2][-6:])
    L.query(sa, 11); got = [line(l) for l in lines(sa, sq)]; print(k, "분개", "같음" if got == want else "다름", got)
